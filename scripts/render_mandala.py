#!/usr/bin/env python3
"""曼荼羅の仕様 YAML から、1 枚の PPTX を描画する。

配置は固定の規則だけで決め、文字は縮小しない（本文は font_pt、既定 6pt）。
  上から  タイトル帯 → 全体の流れ（lead）→ 時系列の帯（timeline。あれば）
         → 節の箱（columns 列の新聞の段組み。節の順に上の列から詰め、項目の切れ目で次の列に移動する。
           列の高さの上限を二分探索で引き下げて列の高さを統一し、各列の最後の箱は下端まで延長する）
         → 注記（notes）→ 出典の一文（footer）

書体は YAML の font（既定 BIZ UDPゴシック。PowerPoint の書体名）。
箱の高さは段落ごとの行数で決める。行数はまずその書体の字幅表（TTF から make_widths.py で作成したもの。
~/.cache/kasumigaseki-mandala/widths/<書体名>.json。BIZ UDPゴシックは、無ければ同梱の assets/bizudp_widths.json。
描画にフォントは必要ない）で見積もり、PowerPoint（WSL から COM。
powerpoint.py）が使えれば、段落を 1 つずつ格納した測定用の PPTX を measure_lines.ps1 で開き
実際に折り返した行数を計数し、その行数で再配置する。計測した行数は <base>.build/measured.json に保存し、
次回描画するときは、記録にない段落（言い回しを変更したもの・幅が変化したもの）だけを計測する。行間・段落後の間隔は PowerPoint と同じく
整数 pt に丸めて使う（half()）。

<base> は YAML のパスから拡張子を除いたもの。切り出した図（<base>.figures/）と計測した行数は、PPTX をどこに
出力しても YAML の隣のものを使う（ほかのスクリプトと同じく、YAML の名前から決める）。

はみ出し・余白は標準出力に簡潔に出力する（何も無ければ「収まりました」の 1 行）。対処の順序も「→」の行で出力する。
はみ出したら文字を縮小せず、項目も削除せず、YAML の言い回しを簡潔にして再描画する。

Usage:
    render_mandala.py <spec.yaml> <out.pptx> [--no-measure]
"""

import argparse
import json
import os
import re
import subprocess
import sys
import zlib
from functools import lru_cache
from pathlib import Path

import yaml
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import powerpoint as PP  # noqa: E402

# スクリプトとして実行したときも、picture.py の `import render_mandala` がこのモジュールを参照するようにする
# （picture.py と QUERIES・MEASURED を共有する）
sys.modules.setdefault("render_mandala", sys.modules[__name__])

DEFAULT_FACE = "BIZ UDPゴシック"
FACE = DEFAULT_FACE              # 描画する書体（set_face() が YAML の font で置き換える）
MM = 72 / 25.4                     # 1mm を pt に
PAGE_MM = (297, 210)               # 用紙（A4 横）の幅・高さ
# 色のサイクル。ハブ（picture）・節（columns）・工程表の行に、YAML の順に当てはめる（隣り合う色の色相が離れる並び）。
# 最初の色（テーマの色）はタイトルから決め（accent で指定できる）、上下の帯・全体の流れ・時系列の帯もその色にする
CYCLE = ["2E75B6", "C55A11", "00707A", "5B2C83", "38761D", "A61C3C", "7F6000", "595959"]
NAVY, ACCENT, GRAY = "1F3864", "C00000", "6E6E6E"
LINE = 1.2                         # 行の高さ＝文字の大きさ × LINE を整数 pt に丸めたもの（固定行間）
PAD = 1.0 * MM                     # 箱の内側の余白
GAP = 1.2 * MM                     # 箱どうしの隙間
SAFETY = 0.97                      # 見積もりの折り返し幅の安全率（禁則・字詰めの差を吸収する。計測したときは使わない）


# ---------- 文字幅と折り返し ----------

# 同梱の字幅表（再配布できる書体だけ）
BUNDLED = {DEFAULT_FACE: Path(__file__).resolve().parent.parent / "assets" / "bizudp_widths.json"}


def widths_path(face: str) -> Path:
    """この環境で作成した字幅表の置き場所（make_widths.py の出力先）。書体名の空白と / は _ に置換する。"""
    name = "".join("_" if c.isspace() or c in "/\\" else c for c in face)
    return Path(os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache") / "kasumigaseki-mandala" / "widths" / f"{name}.json"


def set_face(spec: dict):
    """描画する書体を YAML の font に設定する（字幅表もその書体のものに切り替える）。"""
    global FACE
    face = str(spec.get("font") or DEFAULT_FACE).strip()
    if face != FACE:
        FACE = face
        _w.cache_clear()


@lru_cache(maxsize=None)
def _widths(face: str) -> dict:
    """書体の字幅表。太字か → {字: 1pt あたりの幅}。表に無い字は全角（1.0）。"""
    paths = [widths_path(face)] + ([BUNDLED[face]] if face in BUNDLED else [])   # この環境で作成したものを優先する
    for path in paths:
        try:
            t = json.loads(path.read_text(encoding="utf-8"))
        except OSError:
            continue
        u = t["units"]
        return {bold: {chr(int(k, 16)): v / u for k, v in t[key].items()}
                for bold, key in ((False, "regular"), (True, "bold"))}
    sys.exit(f"{face} の字幅表がありません。scripts/run make_widths.py --face '{face}' で作成する"
             f"（{paths[0]} に出力する。Linux 側に書体が無ければ --file で TTF を指定する）")


@lru_cache(maxsize=None)
def _w(ch: str, bold: bool) -> float:
    return _widths(FACE)[bold].get(ch, 1.0)   # 1pt あたりの幅


NO_HEAD = set("、。，．・）」』〕】〉》％!?！？:：;；ーぁぃぅぇぉっゃゅょァィゥェォッャュョ")
TOKEN = re.compile(r"[A-Za-z0-9][A-Za-z0-9.,%/&+\-]*|\s|.", re.S)


def wrap_lines(runs, width_pt: float, first_indent: float = 0.0, indent: float = 0.0) -> int:
    """runs = [(text, pt, bold), ...] を width_pt で折り返したときの行数。
    英数字は語の単位で、それ以外は 1 字ずつ折り返す。行頭禁則の字は前の字ごと次の行へ移動する。"""
    width = width_pt * SAFETY
    toks = []
    for text, pt, bold in runs:
        for t in TOKEN.findall(text):
            toks.append((t, sum(_w(c, bold) for c in t) * pt))
    lines, x, limit, prev = 1, 0.0, width - first_indent, None
    for t, w in toks:
        if x + w > limit and x > 0:
            if t.isspace():
                continue
            lines += 1
            limit = width - indent
            if t[0] in NO_HEAD and prev is not None:
                x = prev[1]
            else:
                x = 0.0
        x += w
        prev = (t, w)
        while x > limit:            # 1 語が行より長い
            lines += 1
            x -= limit
            limit = width - indent
    return lines


# ---------- 文字の装飾（Markdown の書き方: **強調**・[内容](URL)） ----------

LINK = r"\[([^\[\]\n]+)\]\((https?://[^\s()]+)\)"
MARKUP = re.compile(r"\*\*(.+?)\*\*|" + LINK)       # 左から順に、最初に現れたものを解釈する
URL = re.compile(r"https?://")


def emph_runs(text, pt: float, bold=False, color=None, url=None):
    """YAML の文字を run の列にする。**…** は強調（赤の太字）、[内容](URL) はリンク（内容だけを表示し、文字の色は変えず
    下線を付ける）。入れ子にできる（**[内容](URL)**・[**内容**](URL)）。
    run は (text, pt, bold, color)。リンクは 5 つ目に URL を付けた (text, pt, bold, color, URL)。
    折り返しの見積もり・計測は表示される文字だけで行う（** と URL は幅に入らない）。"""
    text, out, k = str(text or ""), [], 0

    def put(t):
        if t:
            out.append((t, pt, bold, color, url) if url else (t, pt, bold, color))
    for m in MARKUP.finditer(text):
        put(text[k:m.start()])
        if m.group(1) is not None:
            out += emph_runs(m.group(1), pt, True, ACCENT, url)
        else:
            out += emph_runs(m.group(2), pt, bold, color, m.group(3))
        k = m.end()
    put(text[k:])
    return out


def plain(text) -> str:
    """表示される文字（装飾の記号を除き、[内容](URL) を内容だけにしたもの）。字数・数字の照合に使う。"""
    return "".join(r[0] for r in emph_runs(text, 1.0))


def bare_urls(spec) -> list:
    """描画する文字のうち、URL が [内容](URL) の形でなくそのまま書かれている場所（footer・hubs#1.items#3.points#2 など）。
    材料（materials）と図の取得先（figures の doc）は描画しないので除く。"""
    out = []

    def walk(v, where):
        if isinstance(v, dict):
            for k, x in v.items():
                if k not in ("materials", "doc"):
                    walk(x, f"{where}.{k}" if where else str(k))
        elif isinstance(v, list):
            for i, x in enumerate(v, 1):
                walk(x, f"{where}#{i}")
        elif isinstance(v, str) and URL.search(re.sub(LINK, "", v)):
            out.append(where)
    walk(spec, "")
    return out


def item_label(item: dict):
    """項目の label（見出しの前に、項目の色の太字で出す短い語。日付・分野名など）。旧名の date も受け付ける。"""
    return item.get("label", item.get("date"))


def item_runs(item: dict, pt: float, color: str, sources: str):
    """項目の見出しの行（label・text・出典）。em: true の項目は text も太字（出典は灰色の細字のまま）。
    下線は head_underline() が決める。"""
    runs = []
    if item_label(item):
        runs.append((f"{item_label(item)} ", pt, True, color))
    runs += emph_runs(item.get("text", ""), pt, bool(item.get("em")))
    return runs + src_runs(item, pt, sources)


def src_runs(item: dict, pt: float, sources: str):
    """項目の出典（〔…；…〕。灰色の細字）の run。sources が inline でないとき・src の無い項目は []。"""
    if sources != "inline" or not item.get("src"):
        return []
    src = item["src"] if isinstance(item["src"], list) else [item["src"]]
    return emph_runs("〔" + "；".join(map(str, src)) + "〕", pt * 0.85, False, GRAY)


def head_underline(item: dict, start: int, runs: list, sources: str):
    """em: true の項目の見出しの段落に付ける、下線の run の範囲（text の先頭から出典の手前まで。label には引かない）。
    start は item_runs() の run が始まる位置。em でなければ (0, 0)。
    下線は字の幅を変えないので、折り返し（行数の見積もり・計測）には関係しない。"""
    if not item.get("em"):
        return (0, 0)
    return (start + (1 if item_label(item) else 0), len(runs) - len(src_runs(item, 1.0, sources)))


# ---------- PPTX への書き込み ----------

def _rgb(h):
    return RGBColor.from_string(h)


def box(slide, x, y, w, h, fill=None, line=None, line_w=0.5, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = _rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = _rgb(line)
        s.line.width = Pt(line_w)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    tf = s.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = tf.margin_right = Pt(PAD)
    tf.margin_top = tf.margin_bottom = Pt(PAD * 0.6)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    return s


def half(x: float) -> float:
    """整数 pt に丸める。PowerPoint は固定行間・段落後の間隔を整数 pt に丸めて加算する
    （5.5pt×1.2＝6.6pt も 6pt×1.2＝7.2pt も 1 行 7pt になる。実測で確認した）ので、
    描画する値と見積もりに使う値を最初から統一しておく。"""
    return float(round(x))


def pitch(pt: float) -> float:
    """行の高さ（固定行間）。"""
    return half(pt * LINE)


def _set_face(run):
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", FACE)


HLINK_CLR = "{A12FA001-AC4F-418D-AE19-62706E023703}"     # リンクの文字の色を指定する拡張（Office 2019 以降）
HLINK_NS = "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor"


def link(run, url: str):
    """run をリンクにする。文字の色は run の色のまま（PowerPoint の既定ではテーマの青になり、強調の赤や
    濃い地の白い文字も青になる）。下線は PowerPoint が付ける。書体の指定（a:latin・a:ea）より後に呼ぶ（rPr の子の順序）。"""
    run.hyperlink.address = url
    click = run._r.get_or_add_rPr().find(qn("a:hlinkClick"))
    lst = click.makeelement(qn("a:extLst"), {})
    ext = lst.makeelement(qn("a:ext"), {"uri": HLINK_CLR})
    ext.append(ext.makeelement(f"{{{HLINK_NS}}}hlinkClr", {"val": "tx"}))
    lst.append(ext)
    click.append(lst)


def write_paras(shape, paras, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
    """paras = [{"runs": [(text, pt, bold, color[, URL])], "pt": 行の基準 pt, "hang": 字下げ pt, "after": 段落後 pt}]
    URL の付いた run（emph_runs() が [内容](URL) から作る）はリンクにする。"""
    tf = shape.text_frame
    tf.vertical_anchor = anchor
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.line_spacing = Pt(pitch(p["pt"]))
        para.space_before = Pt(0)
        para.space_after = Pt(half(p.get("after", 0)))
        if p.get("hang"):
            pPr = para._p.get_or_add_pPr()
            pPr.set("marL", str(int(Pt(p["hang"]))))
            pPr.set("indent", str(-int(Pt(p["hang"]))))
        u0, u1 = p.get("u", (0, 0))                   # 下線を引く run の範囲（強調する項目の見出し）
        for k, (text, pt, bold, color, *url) in enumerate(p["runs"]):
            r = para.add_run()
            r.text = text
            r.font.size = Pt(pt)
            r.font.bold = bool(bold)
            r.font.color.rgb = _rgb(color or "000000")
            if u0 <= k < u1:
                r.font.underline = True
            _set_face(r)
            if url:
                link(r, url[0])


MEASURED: dict = {}    # 段落と幅 → PowerPoint が実際に折り返した行数（measure() と load_measured() が格納する）
QUERIES: dict = {}     # 描画中に高さの問い合わせがあり、MEASURED に無かった段落と幅（測定対象）
USED: set = set()      # 描画中に MEASURED から参照した段落と幅（save_measured() が保存するもの）
MEASURE_FORMAT = 1     # write_paras() の段落の構成（字下げ・行間など）を変更したら値を上げる。記録済みの行数を破棄する


def _key(p, width):
    return (tuple((t, pt, bool(b)) for t, pt, b, *_ in p["runs"]), p["pt"], round(p.get("hang", 0.0), 2),
            round(width, 2))


def paras_height(paras, width) -> float:
    """段落の高さの合計。PowerPoint で計測した行数があればそれを、無ければ字幅表での見積もりを使う。"""
    h = 0.0
    for p in paras:
        k = _key(p, width)
        if k in MEASURED:
            n = MEASURED[k]
            USED.add(k)
        else:
            runs = [(t, pt, b) for t, pt, b, *_ in p["runs"]]
            n = wrap_lines(runs, width - p.get("hang", 0.0), 0.0, 0.0)
            QUERIES[k] = (p, width)
        h += n * pitch(p["pt"]) + half(p.get("after", 0))
    return h


def tail(paras) -> float:
    """段落の束の最後の段落後の間隔（箱の末尾では加算されない分）。"""
    return half(paras[-1].get("after", 0)) if paras else 0.0


def load_measured(work: Path):
    """前回計測した行数（<base>.build/measured.json）を MEASURED に読み込む。形式が異なれば読み込まない。"""
    try:
        t = json.loads((work / "measured.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return
    if t.get("format") != MEASURE_FORMAT or t.get("face") != FACE:
        return
    for e in t.get("lines") or []:
        k = (tuple((r[0], r[1], bool(r[2])) for r in e["runs"]), e["pt"], e["hang"], e["width"])
        MEASURED[k] = int(e["n"])


def save_measured(work: Path):
    """最後の描画で使った計測済みの行数だけを保存する（古い言い回しの分は破棄する）。"""
    lines = [{"runs": [list(r) for r in k[0]], "pt": k[1], "hang": k[2], "width": k[3], "n": MEASURED[k]}
             for k in sorted(USED, key=repr)]
    work.mkdir(parents=True, exist_ok=True)
    (work / "measured.json").write_text(
        json.dumps({"format": MEASURE_FORMAT, "face": FACE, "lines": lines}, ensure_ascii=False, indent=0) + "\n",
        encoding="utf-8")


def measure(work: Path) -> int:
    """QUERIES の段落を 1 つずつ箱に格納した PPTX を作成し、PowerPoint で行数を計数して MEASURED に格納する。"""
    items = list(QUERIES.items())
    if not items:
        return 0
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(1500), Pt(1500)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for i, (k, (p, width)) in enumerate(items):
        b = box(slide, 10, 10, width + 2 * PAD, 1400)
        b.name = f"q{i}"
        write_paras(b, [{**p, "after": 0}])
    work.mkdir(parents=True, exist_ok=True)
    probe = work / "measure_probe.pptx"
    prs.save(probe)
    try:
        r = PP.run_ps1("measure_lines.ps1", Path=probe)
    except subprocess.TimeoutExpired:
        print("? PowerPoint の処理が時間内に完了しなかったので、行数は見積もりのままです")
        QUERIES.clear()
        return 0
    if r.returncode == 0:
        probe.unlink(missing_ok=True)
    got = 0
    for line in r.stdout.splitlines():
        idx, _, n = line.strip().partition("\t")
        if idx.isdigit() and n.strip().isdigit():
            MEASURED[items[int(idx)][0]] = int(n)
            got += 1
    if got < len(items):
        print(f"? PowerPoint で計測できなかった段落が {len(items) - got} 個あります（見積もりのまま）"
              + (f": {r.stderr.strip()[:200]}" if r.stderr.strip() else ""))
    QUERIES.clear()
    return got


# ---------- 色 ----------

def tint(hex_, f):
    """白と混合した色（f=0 で元の色、1 で白）。"""
    r, g, b = (int(hex_[i:i + 2], 16) for i in (0, 2, 4))
    return "".join(f"{int(c + (255 - c) * f):02X}" for c in (r, g, b))


def _hex(c) -> str:
    return str(c).strip().lstrip("#").upper()


def palette(spec) -> list:
    """色のサイクル（palette を書けばその順）。"""
    return [_hex(c) for c in spec["palette"]] if spec.get("palette") else CYCLE


def theme_start(spec) -> int:
    """テーマの色（サイクルの最初に使う色）の番号。accent を書けばその色、無ければタイトルから決める
    （同じタイトルなら毎回同じ。CYCLE の最後の灰は最初の色にしない）。"""
    pal = palette(spec)
    acc = _hex(spec.get("accent") or "")
    if acc in pal:
        return pal.index(acc)
    n = len(pal) - 1 if pal is CYCLE else len(pal)
    return zlib.crc32(str(spec.get("title", "")).encode("utf-8")) % max(n, 1)


def accent(spec) -> str:
    """テーマの色。"""
    return palette(spec)[theme_start(spec)]


def cycle_colors(spec, groups) -> list:
    """グループ（ハブ・節）の色。テーマの色から YAML の順にサイクルを回す。color を書いたグループはその色。"""
    pal, start = palette(spec), theme_start(spec)
    return [_hex(g["color"]) if isinstance(g, dict) and g.get("color") else pal[(start + i) % len(pal)]
            for i, g in enumerate(groups)]


# ---------- 部品ごとの段落と高さ ----------

POS = ("inner", "outer")
COLUMN_ORDER = {"inner": 0, None: 1, "outer": 2}     # columns の節の中の項目の順序（pos）


def item_pos(it):
    """項目の pos（inner・outer。それ以外は None）。picture では配置の目安（outer は外枠の側、inner は札の近く）、
    columns では節の中の順序（inner → 印なし → outer）。"""
    return it.get("pos") if isinstance(it, dict) and it.get("pos") in POS else None


def section_groups(sec, pt, color, sources):
    """項目ごとの段落の束（下位の箇条書き points を含む）。列の切れ目は束の間にだけ設ける。
    項目は pos で inner → 印なし → outer の順に並べる（同じなら YAML の順）。"""
    groups = []
    bullet = "・"
    hang = _w(bullet, False) * pt
    for it in sorted(sec.get("items", []), key=lambda it: COLUMN_ORDER[item_pos(it)]):
        runs = [(bullet, pt, False, color)] + item_runs(it, pt, color, sources)
        g = [{"runs": runs, "pt": pt, "hang": hang, "after": pt * 0.25, "u": head_underline(it, 1, runs, sources)}]
        for p in it.get("points") or []:
            g.append({"runs": [("－", pt, False, GRAY)] + emph_runs(p, pt, bool(it.get("em"))), "pt": pt,
                      "hang": hang * 2, "after": pt * 0.15})
        groups.append(g)
    return groups


def section_heading(i, sec, pt, cont=False):
    num = sec.get("number", i + 1)
    runs = [(f"{num}. " if num else "", pt, True, "FFFFFF")] + emph_runs(sec["heading"], pt, True, "FFFFFF")
    if cont:
        runs.append(("（続き）", pt * 0.85, False, "FFFFFF"))
    return [{"runs": runs, "pt": pt}]


# ---------- 全体 ----------

def render(spec: dict, out: Path, base: Path):
    """spec を描画して out に保存し、報告の行の列を返す。図は <base>.figures/ から読む。"""
    QUERIES.clear()
    USED.clear()
    set_face(spec)
    W_mm, H_mm = PAGE_MM
    W, H = W_mm * MM, H_mm * MM
    pt = float(spec.get("font_pt", 6))
    head_pt = float(spec.get("heading_pt", pt + 1))
    lead_pt = float(spec.get("lead_pt", pt + 1))
    sources = spec.get("sources", "inline")
    margin = float(spec.get("margin_mm", 5)) * MM
    ncol = int(spec.get("columns", 4))
    acc = accent(spec)                               # テーマの色（全体の流れ・時系列の帯）

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    report = []
    # 項目の下位の箇条書きは points だけ。sub は描画しないので、記載されていれば通知する
    subs = [f"「{g.get('name') or g.get('heading', '')}」#{i}"
            for g in (spec.get("hubs") or []) + (spec.get("sections") or [])
            for i, it in enumerate(g.get("items") or [], 1) if "sub" in it]
    if subs:
        report.append(f"✗ 項目の sub は描画しません（{len(subs)} 個。{subs[0]} など）。下位の箇条書きは points に書く")
    bad = [f"「{g.get('name') or g.get('heading', '')}」#{i}"
           for g in (spec.get("hubs") or []) + (spec.get("sections") or [])
           for i, it in enumerate(g.get("items") or [], 1) if "pos" in it and item_pos(it) is None]
    if bad:
        report.append(f"✗ 項目の pos は outer か inner です（{len(bad)} 個。{bad[0]} など。印の無い項目として描画した）")
    urls = bare_urls(spec)
    if urls:
        report.append(f"? URL がそのまま書かれています（{len(urls)} か所。{'・'.join(urls[:3])}{' など' if len(urls) > 3 else ''}）。"
                      "[内容](URL) と書く（内容だけを表示し、URL はリンクにする）")

    inner_w = W - 2 * margin
    y = margin

    # タイトル帯
    title_pt = float(spec.get("title_pt", 14))
    tb_h = title_pt * 1.9
    tb = box(slide, margin, y, inner_w, tb_h, fill=NAVY)
    tb.text_frame.margin_left = Pt(PAD * 2)
    runs = [(spec.get("title", ""), title_pt, True, "FFFFFF")]
    if spec.get("subtitle"):
        runs.append((f"（{spec['subtitle']}）", title_pt * 0.7, True, "FFFFFF"))
    write_paras(tb, [{"runs": runs, "pt": title_pt}], anchor=MSO_ANCHOR.MIDDLE)
    if spec.get("meta"):
        mw = inner_w * 0.42
        mb = box(slide, margin + inner_w - mw, y, mw, tb_h)
        mp = [{"runs": emph_runs(spec["meta"], pt * 0.9, color="FFFFFF"), "pt": pt * 0.9}]
        write_paras(mb, mp, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)
        mh = paras_height(mp, mw - 2 * PAD)
        if mh > tb_h - PAD:
            report.append(f"✗ meta がタイトル帯に収まりません（{mh / MM:.1f}mm > {(tb_h - PAD) / MM:.1f}mm）。短縮してください")
    y += tb_h + GAP

    if spec.get("layout") == "picture":
        # 絵になった曼荼羅（picture.py）。出典の一文だけここで下部に配置する
        import picture
        bottom = H - margin
        if spec.get("footer"):
            fp = [{"runs": emph_runs(spec["footer"], pt * 0.9, False, GRAY), "pt": pt * 0.9}]
            fh = paras_height(fp, inner_w)
            fb = box(slide, margin, bottom - fh, inner_w, fh)
            fb.text_frame.margin_top = fb.text_frame.margin_bottom = Pt(0)
            write_paras(fb, fp, align=PP_ALIGN.RIGHT)
            bottom -= fh + GAP * 0.5
        picture.draw(slide, spec, margin, y, inner_w, bottom, pt, report, Path(f"{base}.figures"))
        prs.save(out)
        return report

    # 全体の流れ
    lead = spec.get("lead")
    intro = spec.get("intro") or []
    if lead or intro:
        label_w = lead_pt * 6
        texts = ([lead] if lead else []) + list(intro)
        lp = [{"runs": emph_runs(t, lead_pt), "pt": lead_pt, "after": lead_pt * 0.2} for t in texts]
        lw = inner_w - label_w - 2 * PAD
        lh = paras_height(lp, lw) + PAD * 1.2
        lb = box(slide, margin, y, inner_w, lh, fill=tint(acc, 0.9), line=acc, line_w=0.75)
        lb.text_frame.margin_left = Pt(label_w + PAD)
        write_paras(lb, lp)
        lab = box(slide, margin, y, label_w, lh, fill=acc)
        write_paras(lab, [{"runs": [(spec.get("lead_label", "全体の流れ"), lead_pt, True, "FFFFFF")], "pt": lead_pt}],
                    anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
        y += lh + GAP

    # 時系列の帯
    tl = spec.get("timeline") or []
    if tl:
        n = len(tl)
        cw = inner_w / n
        chev_h = head_pt * 2.0
        tps = []
        for t in tl:
            ps = [{"runs": [("・", pt, False, NAVY)] + emph_runs(s, pt), "pt": pt,
                   "hang": _w("・", False) * pt, "after": pt * 0.15}
                  for s in (t.get("items") or ([t["text"]] if t.get("text") else []))]
            tps.append(ps)
        th = max(paras_height(ps, cw - 2 * PAD - 1) for ps in tps) + PAD * 1.2 if any(tps) else 0
        for i, t in enumerate(tl):
            x = margin + i * cw
            shp = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
            c = box(slide, x, y, cw + (chev_h * 0.3 if i < n - 1 else 0), chev_h,
                    fill=t.get("color", acc if not t.get("future") else tint(acc, 0.45)), shape=shp)
            c.text_frame.margin_left = Pt(chev_h * 0.45)
            write_paras(c, [{"runs": [(t.get("when", ""), head_pt, True, "FFFFFF")], "pt": head_pt}],
                        anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
            if th:
                b = box(slide, x + 0.5, y + chev_h + 0.8, cw - 1, th, fill=tint(acc, 0.94), line=tint(acc, 0.6))
                write_paras(b, tps[i])
        y += chev_h + 0.8 + th + GAP

    # 下からの予約（注記・出典）
    bottom = H - margin
    footer = spec.get("footer")
    if footer:
        fp = [{"runs": emph_runs(footer, pt * 0.9, False, GRAY), "pt": pt * 0.9}]
        fh = paras_height(fp, inner_w)
        fb = box(slide, margin, bottom - fh, inner_w, fh)
        fb.text_frame.margin_top = fb.text_frame.margin_bottom = Pt(0)
        write_paras(fb, fp, align=PP_ALIGN.RIGHT)
        bottom -= fh + GAP * 0.5
    notes = spec.get("notes") or []
    if notes:
        np_ = []
        for nt in notes:
            it = nt if isinstance(nt, dict) else {"text": nt}
            np_.append({"runs": [("※", pt, False, GRAY)] + item_runs(it, pt, GRAY, sources), "pt": pt,
                        "hang": _w("※", False) * pt})
        nh = paras_height(np_, inner_w - 2 * PAD) + PAD * 1.2
        nb = box(slide, margin, bottom - nh, inner_w, nh, line="A6A6A6", fill="F7F7F7")
        write_paras(nb, np_)
        bottom -= nh + GAP

    # 節の箱（新聞の段組み：節の順に上の列から詰め、項目の切れ目で次の列に移動する。
    # 列の高さの上限を二分探索で引き下げ、columns 列に収まる最小の高さで詰めて列の高さを統一する）
    secs = spec.get("sections") or []
    if secs:
        col_w = (inner_w - GAP * (ncol - 1)) / ncol
        tw = col_w - 2 * PAD
        box_pad = PAD * 1.2
        prepared = []
        sec_colors = cycle_colors(spec, secs)
        for i, sec in enumerate(secs):
            color = sec_colors[i]
            groups = section_groups(sec, pt, color, sources)       # 項目ごとの段落の束
            heads = [section_heading(i, sec, head_pt, cont) for cont in (False, True)]
            prepared.append((sec, color, groups, [paras_height(g, tw) for g in groups],
                             heads, [paras_height(h, tw) + box_pad for h in heads]))

        def flow(limit):
            """limit を列の下端として詰める。pieces = [列, 上端, sec, color, 見出し, 本文, 見出し高さ, 本文高さ]"""
            pieces, col, cy = [], 0, y
            for sec, color, groups, gh, heads, hhs in prepared:
                k, cont = 0, False
                while True:
                    hp, hh = heads[cont], hhs[cont]
                    room = limit - cy - hh - box_pad
                    take, used = 0, 0.0
                    # 箱の最後の段落の段落後の間隔は PowerPoint が加算しないので、収まるかの判定から差し引く
                    while k + take < len(groups) and used + gh[k + take] - tail(groups[k + take]) <= room + 0.1:
                        used += gh[k + take]
                        take += 1
                    last_col = col >= ncol - 1
                    if groups and take == 0 and cy > y + 0.1 and not last_col:
                        col, cy = col + 1, y          # 1 項目も収まらなければ次の列の先頭から
                        continue
                    if groups and (take == 0 or last_col):   # 列の先頭でも収まらない／最後の列は残りをすべて
                        take = max(1, len(groups) - k if last_col else 1)
                        used = sum(gh[k:k + take])
                    used -= tail(groups[k + take - 1]) if take else 0
                    body = [p for g in groups[k:k + take] for p in g]
                    pieces.append([col, cy, sec, color, hp, body, hh, used + box_pad, used])
                    cy += hh + used + box_pad + GAP
                    k += take
                    cont = True
                    if k >= len(groups):
                        break
                    col, cy = col + 1, y
            return pieces, max(p[1] + p[6] + p[7] for p in pieces)

        pieces, end = flow(bottom)
        if end <= bottom + 0.1:
            lo, hi = y, bottom
            for _ in range(30):
                mid = (lo + hi) / 2
                if flow(mid)[1] <= mid + 0.1:
                    hi = mid
                else:
                    lo = mid
            pieces, _ = flow(hi)
            if bottom - hi > 15 * MM:
                report.append(f"- 列の高さを統一しても下部に {(bottom - hi) / MM:.0f}mm の余白があります"
                              f"（各列の最後の箱を延長して埋めた。材料から項目を追加できる）")
        # はみ出しを報告し、各列の最後の箱は下端まで延長する
        for c in range(ncol):
            ps = [p for p in pieces if p[0] == c]
            if not ps:
                report.append(f"- 列{c + 1} が空です（列数 columns を削減してください）")
                continue
            end = ps[-1][1] + ps[-1][6] + ps[-1][7]
            names = "・".join(dict.fromkeys(str(secs.index(p[2]) + 1) for p in ps))
            if end > bottom + 0.1:
                need = sum(p[6] + p[7] + GAP for p in pieces) - ncol * (bottom - y + GAP)
                report.append(f"✗ 列{c + 1}（節 {names}）が {(end - bottom) / MM:.1f}mm はみ出します"
                              f"（全体では約 {max(need, end - bottom) / MM:.0f}mm 分、"
                              f"1 列 {(bottom - y) / MM:.0f}mm × {ncol} 列に対して）")
            ps[-1][7] = max(ps[-1][7], bottom - ps[-1][1] - ps[-1][6])
        if any(r.startswith("✗ 列") for r in report):
            report.append("  → src を短縮する → 長い項目を簡潔にする（項目の削除・文字の縮小はしない）。"
                          "それでも収まらなければ、sources: none にするかをユーザーに確認する")
        for c, top, sec, color, hp, body, hh, bh, est in pieces:
            x = margin + c * (col_w + GAP)
            hb = box(slide, x, top, col_w, hh, fill=color)
            write_paras(hb, hp, anchor=MSO_ANCHOR.MIDDLE)
            bb = box(slide, x, top + hh, col_w, bh, fill="FFFFFF", line=color, line_w=0.75)
            bb.name = f"body est={est:.2f}"     # 配置に使った文字の高さ（pt）。実測と比較するときの目印
            write_paras(bb, body)

    prs.save(out)
    return report


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec")
    ap.add_argument("out")
    ap.add_argument("--no-measure", action="store_true", help="PowerPoint で行数を計測せず、見積もりだけで描画する")
    a = ap.parse_args()
    spec = yaml.safe_load(Path(a.spec).read_text(encoding="utf-8")) or {}
    set_face(spec)                                    # 計測した行数の照合（load_measured）より前に
    out = Path(a.out)
    base = Path(a.spec).with_suffix("")               # 図・計測した行数の置き場所は YAML の名前から決める
    build_dir = Path(f"{base}.build")                 # 測定用の PPTX と計測した行数を保存する（途中のものの置き場所）
    if not a.no_measure:
        load_measured(build_dir)
    report = render(spec, out, base)
    if a.no_measure or not QUERIES:
        pass                                          # 見積もりだけ、またはすべての段落の行数が記録済み
    elif not PP.available():
        print("? PowerPoint が使えないので、行数は字幅表での見積もりです（箱ごとに ±1 行の誤差が生じることがある。"
              "確認の際に文字のはみ出し・重なりを必ず目視する）")
    else:
        # 記録にない段落を計測し、計測した行数で再配置する。配置が変化すると幅の異なる段落が
        # 新たに問い合わせられることがあるので、問い合わせがなくなるまで（最大 3 回）繰り返す
        for _ in range(3):
            if not measure(build_dir):
                break
            report = render(spec, out, base)
            if not QUERIES:
                break
        save_measured(build_dir)
    print(f"{a.out}: " + ("収まりました" if not any(r.startswith("✗") for r in report) else "修正箇所があります（✗）"))
    for r in report:
        print(r)


if __name__ == "__main__":
    main()
