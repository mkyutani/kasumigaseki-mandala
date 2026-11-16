"""picture の上の帯（formula）と下の帯（band）の型。picture.draw() から呼び出す。

上の帯（formula.type）: 資料全体の論理の骨格。項は terms（text・sub・label・when・value）
  product 掛け算（既定）  「A」×「B」×「C」＝「result」⇒「goal」。group: [i, j] で i〜j 番目の項を括弧で囲む
  sum     積み上げ        「A 3.2兆円」＋「B 1.1兆円」＝「総額 21.3兆円」（項・result に value）
  chain   連鎖            「A」→「B」→「C」⇒「goal」
  cycle   好循環          「A」→「B」→「C」と、C から A に戻る矢印（name に循環の名前）
  shift   転換            【これまで】「A」⇒【これから】「B」（terms の 2 つ。label で見出しを変えられる）
  balance 両立            「A」⇄「B」＝「result」⇒「goal」
  pillars 柱と土台        屋根に goal、柱に terms、土台に base
  targets 数値目標        項ごとに when・text（指標）・value（目標値）。title で左に見出し
  phases  段階            矢羽根の中に when・text・sub。⇒「goal」
  ratio   比率            「result」＝ terms[0]（分子）／ terms[1]（分母）⇒「goal」
  none    上の帯を描画しない
  ops で項の間の記号を変えられる（product・sum・chain・cycle・balance・shift）

下の帯（band.type）: 今後と補足情報。見出しは title（省略で型ごとの既定）
  schedule これから（既定） items: label（時期）・text
  roadmap  工程表          periods（列の見出し）・lanes: [{name, bars: [{from, to, text}]}]（from・to は periods の値）
  budget   予算            items: label（府省）・value（金額）・text。total: {label, value}。金額が読めれば棒を付ける
  kpi      指標            items: label（指標）・now（現状）・target（目標）・when・text
  actors   主体別の役割    items: label（主体。札）・text
  structure 推進体制       nodes: [{name, sub, children: [...]}]（左から右へ広がる組織図）
  laws     法制度          items: label（法律名）・status（成立・審議中・検討中など。色付きの札）・text
  issues   残る課題        items: text（label を省略すると「課題 1」…）
  global   海外の動向      items: label（国・地域。札）・text
  numbers  数字で見る      items: value（大きな数字）・text

どの型も layout（top()・bottom()）が (高さ, draw(slide, x, y)) を返す。文字の箱は矩形にし（行数の計測と一致させる）、
矢羽根・三角形・矢印などの形は、文字を持たない飾りとして下に敷く。
"""

import re
import unicodedata

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

import render_mandala as M
from parts import line, rounded, text_w, tint

GRAY = "7F7F7F"
MID, CENTER, LEFT = MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER, PP_ALIGN.LEFT

TOP_OPS = {"product": "×", "sum": "＋", "chain": "→", "cycle": "→", "balance": "⇄", "shift": "⇒"}
QUOTED = {"product", "sum", "chain", "cycle", "balance", "shift"}       # text を「」で囲む型
TOP_TYPES = ("product", "sum", "chain", "cycle", "shift", "balance", "pillars", "targets", "phases", "ratio", "none")
BOTTOM_TITLE = {"schedule": "これから", "roadmap": "工程表", "budget": "予算", "kpi": "指標", "actors": "主体別の役割",
                "structure": "推進体制", "laws": "法制度", "issues": "残る課題", "global": "海外の動向",
                "numbers": "数字で見る"}
STATUS_COLOR = [(("成立", "施行", "公布", "決定"), "38761D"), (("審議", "提出", "国会"), "C55A11"),
                (("検討", "予定", "調整", "準備"), GRAY)]


# ---------- テーマの色 ----------
# 上下の帯の色は、テーマの色（M.accent()）から作る。set_theme() が描画の前に設定する
BG = FG = EDGE = BAND_BG = BAND_EDGE = BAR = ""
LANES = []                                       # 工程表の行の色（テーマの色から回したサイクル）
TAG_COLOR = {}


def set_theme(spec):
    """テーマの色から、上下の帯の色を決める（picture.draw() が描画の前に呼ぶ）。"""
    global BG, FG, EDGE, BAND_BG, BAND_EDGE, BAR, LANES, TAG_COLOR
    acc = M.accent(spec)
    FG, BG, EDGE = acc, M.tint(acc, 0.86), M.tint(acc, 0.5)            # 上の帯の文字・地・線
    BAND_BG, BAND_EDGE, BAR = M.tint(acc, 0.94), M.tint(acc, 0.35), acc   # 下の帯の地・枠・予算の棒
    pal, start = M.palette(spec), M.theme_start(spec)
    LANES = pal[start:] + pal[:start]
    TAG_COLOR = {"actors": acc, "global": acc, "issues": M.ACCENT}     # 課題の札は強調の赤のまま


set_theme({})


# ---------- 共通 ----------

def ph(ps, width) -> float:
    """箱の幅 width に段落 ps を入れたときの文字の高さ（左右の余白を除いた幅で折り返す）。"""
    return M.paras_height(ps, width - 2 * M.PAD) if ps else 0.0


def write(slide, x, y, w, h, ps, anchor=MID, align=CENTER, **kw):
    """矩形の箱を置いて段落を書く（kw は M.box() の塗り・線）。"""
    b = M.box(slide, x, y, w, h, **kw)
    if ps:
        M.write_paras(b, ps, anchor=anchor, align=align)
    return b


def label_box(slide, x, y, w, h, s, pt, fill=M.NAVY):
    """白抜きの見出し（帯の左端の見出し・札）。"""
    b = rounded(M.box(slide, x, y, w, h, fill=fill), 0.15)
    b.text_frame.margin_top = b.text_frame.margin_bottom = Pt(0)
    M.write_paras(b, [{"runs": [(s, pt, True, "FFFFFF")], "pt": pt}], anchor=MID, align=CENTER)
    return b


def title_width(title, pt) -> float:
    """左端の見出しの幅（4〜8 字。1 行に収める）。"""
    return min(max(text_w([(title, pt + 2, True, None)]) + 2 * M.PAD + 4.0, (pt + 2) * 4 + 2 * M.PAD + 4.0),
               (pt + 2) * 8)


def natural(ps) -> float:
    return max((text_w(p["runs"]) for p in ps), default=0.0) + 2 * M.PAD


def fit(nat, room):
    """自然な幅 nat を、合計が room になるよう配分する（足りなければ比例して縮め、余りは均等に足す）。"""
    if not nat:
        return []
    total = sum(nat) or 1.0
    scale = min(1.0, room / total)
    extra = (room - total * scale) / len(nat)
    return [n * scale + extra for n in nat]


def as_dict(t):
    return t if isinstance(t, dict) else {"text": t}


# ---------- 上の帯 ----------

def cell(t, pt, color, quote=True, label=None):
    """上の帯の項の段落: 見出し（label・when）・「text」・value・sub。"""
    t = as_dict(t or {})
    big = pt + 5
    ps = []
    lab = t.get("label") or t.get("when") or label
    if lab:
        ps.append({"runs": M.emph_runs(str(lab), pt + 1, True, color), "pt": pt + 1})
    if t.get("text"):
        s = str(t["text"])
        ps.append({"runs": M.emph_runs(f"「{s}」" if quote else s, big, True, color), "pt": big})
    if t.get("value"):
        ps.append({"runs": M.emph_runs(str(t["value"]), big + 1, True, M.ACCENT), "pt": big + 1})
    if t.get("sub"):
        ps.append({"runs": M.emph_runs(str(t["sub"]), pt, color="404040"), "pt": pt})
    return ps


def top(f, w, pt, report):
    """上の帯。(高さ, draw(slide, x, y)) を返す（描画しないときは (0, None)）。"""
    kind = str(f.get("type", "product"))
    if kind not in TOP_TYPES:
        report.append(f"✗ formula の type「{kind}」はありません（{'・'.join(TOP_TYPES)}）")
        kind = "product"
    if kind == "none":
        return 0.0, None
    if kind == "pillars":
        return top_pillars(f, w, pt)
    if kind == "ratio":
        return top_ratio(f, w, pt)
    return top_row(f, w, pt, kind)


def top_row(f, w, pt, kind):
    """項を横一列に並べる型（product・sum・chain・cycle・shift・balance・targets・phases）。"""
    big = pt + 5
    terms = list(f.get("terms") or [])
    op = TOP_OPS.get(kind)
    ops = list(f.get("ops") or ([op] * max(len(terms) - 1, 0) if op else []))
    quote = kind in QUOTED
    group = f.get("group") if kind in ("product", "sum") else None
    first = {0: "これまで", 1: "これから"} if kind == "shift" else {}
    parts = []                                       # [種類, 段落 or 記号]。種類は term・op・paren
    for i, t in enumerate(terms):
        if group and i == group[0]:
            parts.append(["paren", "("])
        parts.append(["term", cell(t, pt, GRAY if kind == "shift" and i == 0 else FG, quote, first.get(i))])
        if group and i == group[1]:
            parts.append(["paren", ")"])
        if i < len(terms) - 1 and ops:
            parts.append(["op", ops[i] if i < len(ops) else ops[-1]])
    if f.get("result"):
        parts += [["op", "＝"], ["term", cell(f["result"], pt, M.ACCENT, quote)]]
    if f.get("goal"):
        parts += [["op", "⇒"], ["term", cell(f["goal"], pt, M.NAVY, quote)]]
    title = str(f.get("title") or "")
    title_w = title_width(title, pt) if title else 0.0
    op_w = big * 1.6
    shift_w = big * 3.0                              # shift の「これまで ⇒ これから」の太い矢印
    paren_max = big * 1.9                            # 括弧の字の大きさの上限（項の 2 行にかかる高さ）
    paren_w = M._w("(", False) * paren_max * 1.3     # 箱の左右の余白は 0。字幅ちょうどだと PowerPoint が描画しない
    notch = big * 1.0 if kind == "phases" else 0.0   # 矢羽根の切れ込み（phases）
    overlap = notch - M.GAP * 0.5                    # 矢羽根どうしの重なり
    n_phase = len(terms) if kind == "phases" else 0

    def op_width(k, j):
        if k == "paren":
            return paren_w
        return shift_w if kind == "shift" and j == 1 else op_w

    fixed = sum(op_width(k, j) for j, (k, _) in enumerate(parts) if k != "term")
    room = w - title_w - (M.GAP * 1.5 if title else 0) - fixed + overlap * max(n_phase - 1, 0)
    term_ps = [v for k, v in parts if k == "term"]
    nat = [natural(ps) + (2 * notch if ti < n_phase else 0) for ti, ps in enumerate(term_ps)]
    widths = fit(nat, room)
    heights = [ph(ps, cw - (2 * notch if ti < n_phase else 0)) for ti, (ps, cw) in enumerate(zip(term_ps, widths))]
    row_h = max(heights, default=big) + M.PAD * 1.6
    ret_h = M.pitch(pt) + M.PAD * 3 if kind == "cycle" and len(terms) >= 2 else 0.0
    h = row_h + ret_h

    def draw(slide, x, y):
        rounded(M.box(slide, x, y, w, h, fill=BG, line=EDGE, line_w=0.75), 0.12)
        cx = x
        if title:
            label_box(slide, x + M.GAP * 0.5, y + M.PAD * 0.8, title_w, row_h - M.PAD * 1.6, title, pt + 2)
            cx += title_w + M.GAP * 1.5
        mids = []                                    # 項の中央の x（cycle の戻りの矢印）
        ti = 0
        for j, (k, v) in enumerate(parts):
            if k == "op":
                ow = op_width(k, j)
                if kind == "shift" and j == 1:
                    M.box(slide, cx + ow * 0.1, y + row_h * 0.3, ow * 0.8, row_h * 0.4, fill=FG, shape=MSO_SHAPE.RIGHT_ARROW)
                else:
                    write(slide, cx, y, ow, row_h, [{"runs": [(v, big + 3, True, FG)], "pt": big + 3}])
                cx += ow
            elif k == "paren":                       # 括弧は項の 2 行（text と sub）にかかる高さで描画する
                pp = min(row_h * 0.95, paren_max)
                b = M.box(slide, cx, y, paren_w, row_h)
                b.text_frame.margin_left = b.text_frame.margin_right = Pt(0)
                M.write_paras(b, [{"runs": [(v, pp, False, FG)], "pt": pp}], anchor=MID, align=CENTER)
                cx += paren_w
            else:
                cw = widths[ti]
                if ti < n_phase:                     # 矢羽根（文字の無い形）の上に文字の箱
                    s = M.box(slide, cx, y + M.PAD * 0.6, cw, row_h - M.PAD * 1.2, fill="FFFFFF", line=EDGE,
                              line_w=0.75, shape=MSO_SHAPE.PENTAGON if ti == 0 else MSO_SHAPE.CHEVRON)
                    s.adjustments[0] = min(notch / max(min(cw, row_h - M.PAD * 1.2), 1.0), 1.0)
                    write(slide, cx + notch, y, cw - 2 * notch, row_h, v)
                    nxt = parts[j + 1][0] if j + 1 < len(parts) else None
                    cx += cw - (overlap if nxt == "term" and ti + 1 < n_phase else 0)
                else:
                    write(slide, cx, y, cw, row_h, v)
                    mids.append(cx + cw / 2)
                    cx += cw
                ti += 1
        if ret_h:                                    # 最後の項から最初の項へ戻る矢印と、循環の名前
            x0, x1 = mids[0], mids[len(terms) - 1]
            y0, y1 = y + row_h - M.PAD * 0.4, y + row_h + ret_h * 0.45
            line(slide, x1, y0, x1, y1, FG, width=1.5)
            line(slide, x1, y1, x0, y1, FG, width=1.5)
            line(slide, x0, y1, x0, y0, FG, width=1.5, head=True)
            name = str(f.get("name") or "")
            if name:
                runs = M.emph_runs(name, pt + 1, True, FG)
                nw = text_w(runs) + 4 * M.PAD
                write(slide, (x0 + x1 - nw) / 2, y1 - (M.pitch(pt + 1) + M.PAD) / 2, nw, M.pitch(pt + 1) + M.PAD,
                      [{"runs": runs, "pt": pt + 1}], fill=BG)
    return h, draw


def top_pillars(f, w, pt):
    """柱と土台: 屋根（三角形）に goal、柱に terms、土台に base。"""
    terms = list(f.get("terms") or [])
    goal = as_dict(f.get("goal") or {})
    base = as_dict(f.get("base") or {})
    roof_ps = cell(goal, pt, M.NAVY, quote=False)
    roof_in = w * 0.17                               # 屋根（台形）の上辺の左右の切り込み
    roof_tw = w * 0.96 - 2 * roof_in                 # 屋根の文字の幅（上辺の幅）
    roof_h = ph(roof_ps, roof_tw) + M.PAD * 1.6
    n = max(len(terms), 1)
    inner = w * 0.9
    pw = (inner - M.GAP * (n - 1)) / n
    pills = [cell(t, pt, FG, quote=True) for t in terms]
    pill_h = max((ph(ps, pw) for ps in pills), default=pt) + M.PAD * 1.6
    base_ps = []
    if base.get("text") or base.get("sub"):
        runs = M.emph_runs(str(base.get("text", "")), pt + 2, True, FG)
        if base.get("sub"):
            runs += [("　", pt, False, None)] + M.emph_runs(str(base["sub"]), pt, color="404040")
        base_ps = [{"runs": runs, "pt": pt + 2}]
    base_h = ph(base_ps, w) + M.PAD * 1.2 if base_ps else 0.0
    gap = M.GAP * 0.4
    h = roof_h + gap + pill_h + (gap + base_h if base_ps else 0.0)

    def draw(slide, x, y):
        roof = M.box(slide, x + w * 0.02, y, w * 0.96, roof_h, fill=BG, line=EDGE, line_w=0.75,
                     shape=MSO_SHAPE.TRAPEZOID)
        roof.adjustments[0] = roof_in / max(min(w * 0.96, roof_h), 1.0)   # 切り込みは短辺に対する比
        write(slide, x + (w - roof_tw) / 2, y, roof_tw, roof_h, roof_ps)
        py, px = y + roof_h + gap, x + (w - inner) / 2
        for ps in pills:
            write(slide, px, py, pw, pill_h, ps, fill="FFFFFF", line=EDGE, line_w=0.75)
            px += pw + M.GAP
        if base_ps:
            write(slide, x, py + pill_h + gap, w, base_h, base_ps, fill=BG, line=EDGE, line_w=0.75)
    return h, draw


def top_ratio(f, w, pt):
    """比率: 「result」＝ 分子（terms[0]）／分母（terms[1]）⇒「goal」。"""
    big = pt + 5
    terms = list(f.get("terms") or []) + [{}, {}]
    res = cell(f.get("result") or {}, pt, M.ACCENT, quote=True)
    nps, dps = cell(terms[0], pt, FG, quote=False), cell(terms[1], pt, FG, quote=False)
    goal = cell(f["goal"], pt, M.NAVY, quote=True) if f.get("goal") else []
    op_w = big * 1.6
    nat = [natural(res), max(natural(nps), natural(dps))] + ([natural(goal)] if goal else [])
    widths = fit(nat, w - op_w * (2 if goal else 1))
    rw, fw, gw = widths[0], widths[1], (widths[2] if goal else 0.0)
    nh, dh = ph(nps, fw) + M.PAD * 1.2, ph(dps, fw) + M.PAD * 1.2
    frac_h = nh + dh + M.PAD
    h = max(ph(res, rw), frac_h, ph(goal, gw)) + M.PAD * 1.6

    def draw(slide, x, y):
        rounded(M.box(slide, x, y, w, h, fill=BG, line=EDGE, line_w=0.75), 0.12)
        op = lambda cx, s: write(slide, cx, y, op_w, h, [{"runs": [(s, big + 3, True, FG)], "pt": big + 3}])
        cx = x
        write(slide, cx, y, rw, h, res)
        cx += rw
        op(cx, "＝")
        cx += op_w
        fy = y + (h - frac_h) / 2
        write(slide, cx, fy, fw, nh, nps)
        line(slide, cx + M.PAD, fy + nh + M.PAD / 2, cx + fw - M.PAD, fy + nh + M.PAD / 2, FG, width=1.5)
        write(slide, cx, fy + nh + M.PAD, fw, dh, dps)
        cx += fw
        if goal:
            op(cx, "⇒")
            write(slide, cx + op_w, y, gw, h, goal)
    return h, draw


# ---------- 下の帯 ----------

def oku(s):
    """金額の文字列（1兆9,913億円・500億円・3,000万円）を億円の数にする。読めなければ None。"""
    s = unicodedata.normalize("NFKC", str(s or "")).replace(",", "")
    found = re.findall(r"(\d+(?:\.\d+)?)\s*(兆|億|千万|百万|万)", s)
    unit = {"兆": 10000.0, "億": 1.0, "千万": 0.1, "百万": 0.01, "万": 0.0001}
    return sum(float(n) * unit[u] for n, u in found) if found else None


def status_color(s: str) -> str:
    for keys, c in STATUS_COLOR:
        if any(k in s for k in keys):
            return c
    return M.NAVY


def item_paras(kind, it, pt, i):
    """下の帯の箱の (段落, 札, 揃え)。札は (文字, 色) か None。"""
    it = as_dict(it)
    lab, txt = str(it.get("label") or ""), str(it.get("text") or "")
    head = {"runs": M.emph_runs(lab, pt + 1, True, M.NAVY), "pt": pt + 1}
    body = {"runs": M.emph_runs(txt, pt), "pt": pt}
    ps, tag, align = [], None, LEFT
    if kind == "schedule":
        ps = [head] * bool(lab) + [body] * bool(txt)
    elif kind == "budget":
        val = str(it.get("value") or "")
        ps = [head] * bool(lab) + [{"runs": M.emph_runs(val, pt + 3, True, M.ACCENT), "pt": pt + 3}] * bool(val) \
            + [body] * bool(txt)
    elif kind == "kpi":
        runs = []
        if it.get("now") is not None:
            runs += [("現状 ", pt * 0.9, False, GRAY)] + M.emph_runs(str(it["now"]), pt + 1) + [(" → ", pt, True, GRAY)]
        runs += M.emph_runs(str(it.get("target") or ""), pt + 3, True, M.ACCENT)
        if it.get("when"):
            runs.append((f"（{it['when']}）", pt * 0.9, False, GRAY))
        ps = [head] * bool(lab) + [{"runs": runs, "pt": pt + 3}] + [body] * bool(txt)
    elif kind in ("actors", "global"):
        tag = (lab, TAG_COLOR[kind]) if lab else None
        ps = [body] * bool(txt)
    elif kind == "laws":
        st = str(it.get("status") or "")
        tag = (st, status_color(st)) if st else None
        ps = [head] * bool(lab) + [body] * bool(txt)
    elif kind == "issues":
        tag = (lab or f"課題 {i + 1}", TAG_COLOR[kind])
        ps = [body] * bool(txt)
    elif kind == "numbers":
        val = str(it.get("value") or "")
        ps = [{"runs": M.emph_runs(val, pt + 6, True, M.ACCENT), "pt": pt + 6}] * bool(val) + [body] * bool(txt)
        align = CENTER
    return ps, tag, align


def frame(slide, x, y, w, h, title, title_h, pt):
    """下の帯の枠と、左端の見出し。"""
    rounded(M.box(slide, x, y, w, h, fill=BAND_BG, line=BAND_EDGE, line_w=1.5), 0.12)
    label_box(slide, x + M.GAP, y + M.PAD * 0.8, title_width(title, pt), title_h, title, pt + 2)


def bottom(band, w, pt, report):
    """下の帯。(高さ, draw(slide, x, y)) を返す（描画しないときは (0, None)）。"""
    kind = str(band.get("type", "schedule"))
    if kind not in BOTTOM_TITLE:
        report.append(f"✗ band の type「{kind}」はありません（{'・'.join(BOTTOM_TITLE)}）")
        kind = "schedule"
    title = str(band.get("title") or BOTTOM_TITLE[kind])
    if kind == "roadmap":
        return bottom_roadmap(band, w, pt, title)
    if kind == "structure":
        return bottom_structure(band, w, pt, title)
    return bottom_row(band, w, pt, kind, title)


def bottom_row(band, w, pt, kind, title):
    """箱を横一列に並べる型（roadmap・structure 以外）。"""
    items = list(band.get("items") or [])
    total = band.get("total") if kind == "budget" else None
    cells = [item_paras(kind, it, pt, i) for i, it in enumerate(items)]
    if total:
        total = as_dict(total)
        cells.append(([{"runs": [(str(total.get("label") or "合計"), pt + 1, True, "FFFFFF")], "pt": pt + 1},
                       {"runs": M.emph_runs(str(total.get("value") or ""), pt + 4, True, "FFFFFF"), "pt": pt + 4}],
                      None, CENTER))
    if not cells:
        return 0.0, None
    title_w = title_width(title, pt)
    n = len(cells)
    iw = (w - title_w - M.GAP * (n + 2)) / n
    tag_h = M.pitch(pt) + M.PAD * 0.6
    amounts = [oku(as_dict(it).get("value")) for it in items] if kind == "budget" else []
    bars = bool(amounts) and all(a is not None and a > 0 for a in amounts)
    bar_h = 1.4 * M.MM if bars else 0.0
    inner = max(ph(ps, iw) + (tag_h + M.PAD * 0.4 if tag else 0.0) for ps, tag, _ in cells) + bar_h
    box_h = inner + M.PAD * 1.2                      # 箱の上下の余白（M.box の文字の余白）
    h = box_h + M.PAD * 1.6

    def draw(slide, x, y):
        frame(slide, x, y, w, h, title, box_h, pt)
        cx, top_ = x + M.GAP * 2 + title_w, y + M.PAD * 0.8
        most = max(amounts) if bars else 0.0
        for k, (ps, tag, align) in enumerate(cells):
            is_total = bool(total) and k == n - 1
            b = rounded(M.box(slide, cx, top_, iw, box_h, fill=M.NAVY if is_total else "FFFFFF",
                              line=None if is_total else "BFBFBF"), 0.1)
            anchor = MID if align == CENTER else MSO_ANCHOR.TOP
            if tag:
                tw = min(text_w([(tag[0], pt, True, None)]) + M.PAD * 3, iw - 2 * M.PAD)
                label_box(slide, cx + M.PAD, top_ + M.PAD * 0.6, tw, tag_h, tag[0], pt, fill=tag[1])
                dy = tag_h + M.PAD * 0.4
                write(slide, cx, top_ + dy, iw, box_h - dy - bar_h, ps, anchor=anchor, align=align)
            elif ps:
                M.write_paras(b, ps, anchor=anchor, align=align)
            if bars and not is_total:                # 金額に比例する棒
                M.box(slide, cx + M.PAD, top_ + box_h - M.PAD * 0.6 - bar_h,
                      max((iw - 2 * M.PAD) * amounts[k] / most, 1.0), bar_h, fill=BAR)
            cx += iw + M.GAP
    return h, draw


def bottom_roadmap(band, w, pt, title):
    """工程表: 列＝periods、行＝lanes。各行に、from〜to の列にかかる矢印の帯（bars）を置く。"""
    periods = [str(p) for p in band.get("periods") or []]
    lanes = list(band.get("lanes") or [])
    if not periods or not lanes:
        return 0.0, None
    title_w = title_width(title, pt)
    name_x = title_w + M.GAP * 2                     # 行の名前の左端（帯の左端から）
    name_w = w * 0.13
    grid_x = name_x + name_w + M.GAP * 0.5
    col = (w - grid_x - M.GAP) / len(periods)
    head_h = M.pitch(pt) + M.PAD * 1.2
    notch = M.pitch(pt) * 0.6
    sp = M.GAP * 0.4

    def idx(v, default):
        s = str(v) if v is not None else ""
        return periods.index(s) if s in periods else default

    rows = []
    for ln in lanes:
        ln = as_dict(ln)
        name_ps = [{"runs": M.emph_runs(str(ln.get("name") or ln.get("text") or ""), pt, True, M.NAVY), "pt": pt}]
        bars = []
        for b in ln.get("bars") or []:
            b = as_dict(b)
            i0 = idx(b.get("from"), 0)
            i1 = idx(b.get("to"), i0)
            i0, i1 = min(i0, i1), max(i0, i1)
            bars.append((i0, col * (i1 - i0 + 1) - sp, [{"runs": M.emph_runs(str(b.get("text") or ""), pt), "pt": pt}]))
        rh = max([ph(name_ps, name_w)] + [ph(ps, bw - notch) for _, bw, ps in bars]) + M.PAD * 1.2
        rows.append((name_ps, bars, rh))
    inner_h = head_h + sum(rh + sp for *_, rh in rows)
    h = inner_h + M.PAD * 1.6
    lane_colors = [M._hex(as_dict(ln)["color"]) if as_dict(ln).get("color") else LANES[i % len(LANES)]
                   for i, ln in enumerate(lanes)]          # テーマの色から行の順にサイクルを回す

    def draw(slide, x, y):
        frame(slide, x, y, w, h, title, inner_h, pt)
        top_ = y + M.PAD * 0.8
        for k, p in enumerate(periods):
            write(slide, x + grid_x + k * col, top_, col - sp, head_h,
                  [{"runs": [(p, pt, True, "404040")], "pt": pt}], fill="F2F2F2")
        ry = top_ + head_h + sp
        for li, (name_ps, bars, rh) in enumerate(rows):
            write(slide, x + name_x, ry, name_w, rh, name_ps, align=LEFT, fill="FFFFFF", line="BFBFBF")
            color = lane_colors[li]
            for i0, bw, ps in bars:
                bx = x + grid_x + i0 * col
                s = M.box(slide, bx, ry, bw, rh, fill=tint(color, 0.78), shape=MSO_SHAPE.PENTAGON)
                s.adjustments[0] = min(notch / max(min(bw, rh), 1.0), 1.0)
                write(slide, bx, ry, bw - notch, rh, ps, align=LEFT)
            ry += rh + sp
    return h, draw


def bottom_structure(band, w, pt, title):
    """推進体制: nodes の木を左から右へ広げた組織図（親は子の上下の中央）。"""
    flat = []                                        # [node, 深さ, 親の番号, 行の位置]

    def walk(node, d, parent):
        node = as_dict(node)
        k = len(flat)
        flat.append([node, d, parent, 0.0])
        for c in node.get("children") or []:
            walk(c, d + 1, k)

    for r in band.get("nodes") or []:
        walk(r, 0, None)
    if not flat:
        return 0.0, None
    title_w = title_width(title, pt)
    area_x = title_w + M.GAP * 2
    depth = max(f[1] for f in flat) + 1
    lvl_gap = M.GAP * 3
    col_w = (w - area_x - M.GAP - lvl_gap * (depth - 1)) / depth

    def node_paras(node, root):
        color = "FFFFFF" if root else M.NAVY
        ps = [{"runs": M.emph_runs(str(node.get("name") or node.get("text") or ""), pt + 1, True, color), "pt": pt + 1}]
        if node.get("sub"):
            ps.append({"runs": M.emph_runs(str(node["sub"]), pt, color="FFFFFF" if root else "404040"), "pt": pt})
        return ps

    paras = [node_paras(f[0], f[1] == 0) for f in flat]
    node_h = max(ph(ps, col_w) for ps in paras) + M.PAD * 1.2
    rows = [0]

    def place(k):
        kids = [j for j, f in enumerate(flat) if f[2] == k]
        if kids:
            got = [place(j) for j in kids]
            pos = (got[0] + got[-1]) / 2
        else:
            pos = rows[0]
            rows[0] += 1
        flat[k][3] = pos
        return pos

    for k, f in enumerate(flat):
        if f[2] is None:
            place(k)
    row_gap = M.GAP * 0.5
    inner_h = rows[0] * node_h + (rows[0] - 1) * row_gap
    h = inner_h + M.PAD * 1.6

    def draw(slide, x, y):
        frame(slide, x, y, w, h, title, inner_h, pt)
        top_ = y + M.PAD * 0.8
        pos = lambda k: (x + area_x + flat[k][1] * (col_w + lvl_gap), top_ + flat[k][3] * (node_h + row_gap))
        for k, f in enumerate(flat):                 # 線（親の右端 → 中間 → 子の左端）
            if f[2] is None:
                continue
            (px, py), (cx, cy) = pos(f[2]), pos(k)
            xm, yp, yc = px + col_w + lvl_gap / 2, py + node_h / 2, cy + node_h / 2
            line(slide, px + col_w, yp, xm, yp, M.NAVY, width=1.0)
            line(slide, xm, yp, xm, yc, M.NAVY, width=1.0)
            line(slide, xm, yc, cx, yc, M.NAVY, width=1.0)
        for k, f in enumerate(flat):
            bx, by = pos(k)
            root = f[1] == 0
            b = rounded(M.box(slide, bx, by, col_w, node_h, fill=M.NAVY if root else "FFFFFF",
                              line=None if root else M.NAVY, line_w=0.75), 0.15)
            M.write_paras(b, paras[k], anchor=MID, align=CENTER)
    return h, draw
