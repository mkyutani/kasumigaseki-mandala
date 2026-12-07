#!/usr/bin/env python3
"""曼荼羅に挿入する図・写真を、材料（PDF・画像）から取得する（picture）。

  list  <spec.yaml>   図を抽出できるものの候補を 1 行ずつ出力する（通信しない）
                      ① materials[] の PDF                       <材料の id>\\tpdf\\t<題名>
                      ② Markdown の材料が ![…](…)・<img src> で参照している画像
                                                                  <画像のパスか URL>\\timage\\t<alt>（<Markdown のファイル名>）
                         パスは Markdown の所在から解決したもの。そのまま doc に書ける
                      ③ materials[] の PowerPoint                 <材料の id>\\tpptx\\t<題名>（to_pdf.py で PDF に変換してから）
  fetch <spec.yaml>   figures[] のうち URL のものを <base>.build/sources/fig-<id>.<拡張子> にダウンロードし、
                      PDF で page の無いものは、ページの一覧画像 fig-<id>.contact-<n>.png（ページ番号付き）を、
                      page のあるものは、そのページの画像 fig-<id>.page-<p>.png（60dpi。crop を決めるため）を作成する
  crop  <spec.yaml>   figures[] を <base>.figures/<id>.png に切り出す。PDF は page が必要。画像は page が必要なく、crop も省略できる

figures[] の書き方（spec.yaml）:
  figures:
    - id: fig1                       # 英数字。ハブの figure: から参照する
      doc: m3                        # 材料の id／PDF か画像のパス（作業フォルダか YAML のフォルダから）／PDF か画像の URL
      page: 3                        # PDF のとき。fetch の一覧を確認して Claude が決める
      crop: [0.05, 0.15, 0.95, 0.90] # 左・上・右・下（ページや画像に対する比）。省略で全体
      caption: 〇〇の実証機（〇〇社）   # 図の下に付記する（render_mandala.py が描画する）
PowerPoint の資料から抽出するときは、先に to_pdf.py で PDF に変換してから、そのパスを doc に書く。

Usage:
    figures.py list <spec.yaml>
    figures.py fetch <spec.yaml>
    figures.py crop <spec.yaml>
"""

import argparse
import os
import re
import subprocess
import sys
from pathlib import Path
from urllib.parse import unquote, urljoin

import yaml
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, str(Path(__file__).resolve().parent))
import materials as MAT  # noqa: E402

THUMB_W = 330
COLS = 5
PER_SHEET = 20
IMG = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tif", ".tiff"}
MD_IMG = re.compile(r"!\[([^\]]*)\]\(\s*(<[^>]+>|[^)\s]+)(?:\s+[\"'][^)]*[\"'])?\s*\)"
                    r"|<img\b[^>]*?\bsrc=[\"']([^\"']+)[\"'][^>]*>", re.I)


def is_url(s: str) -> bool:
    return bool(re.match(r"https?://", s))


def kind_of(where: str) -> str:
    ext = Path(where.split("?")[0]).suffix.lower()
    return "image" if ext in IMG else "pdf" if ext == ".pdf" else "pptx" if ext == ".pptx" else ""


def paths(spec_path: Path):
    stem = spec_path.with_suffix("")
    return Path(f"{stem}.build") / "sources", Path(f"{stem}.figures")


def md_images(m: dict):
    """Markdown の材料が参照している画像を (パスか URL, alt) で順に生成する。"""
    if m.get("path"):
        md = Path(m["path"]).expanduser()
        if md.suffix.lower() != ".md" or not md.exists():
            return
        text, base = md.read_text(encoding="utf-8", errors="replace"), None
    elif m.get("url") and m["url"].split("?")[0].lower().endswith(".md"):
        f = paths_of_url_material(m)
        if not f:
            return
        text, base = f.read_text(encoding="utf-8", errors="replace"), m["url"]
    else:
        return
    for mt in MD_IMG.finditer(text):
        alt = mt.group(1) or ""
        target = (mt.group(2) or mt.group(3) or "").strip("<>")
        if not target or target.startswith("data:"):
            continue
        if is_url(target):
            yield target, alt
        elif base:
            yield urljoin(base, target), alt
        else:
            yield os.path.normpath(Path(m["path"]).expanduser().parent / unquote(target)), alt


def paths_of_url_material(m: dict):
    """materials.py がダウンロードした URL の材料の写し（無ければ None）。"""
    sd = Path(m["_sources"])
    have = [p for p in sd.glob(f"{m['id']}.*") if p.suffix.lower() != ".txt"]
    return have[0] if have else None


def mats(spec: dict, spec_path: Path) -> dict:
    src_dir, _ = paths(spec_path)
    return {str(m["id"]): {**m, "_sources": str(src_dir)} for m in MAT.expand(spec, spec_path)}


def resolve(doc, spec: dict, spec_path: Path) -> dict:
    """doc を {title, kind, path} か {title, kind, url} にする（kind は pdf／image）。"""
    doc = str(doc)
    ms = mats(spec, spec_path)
    if doc in ms:
        m = ms[doc]
        where = str(m.get("path") or m.get("url") or "")
        kind = kind_of(where)
        if kind == "pptx":
            sys.exit(f"材料 {doc} は PowerPoint です（to_pdf.py で PDF に変換して、そのパスを doc に書く）")
        if kind not in ("pdf", "image"):
            sys.exit(f"材料 {doc} は PDF でも画像でもありません")
        title = m.get("title") or Path(where.split("?")[0]).name
        if m.get("path"):
            return {"title": title, "kind": kind, "path": str(Path(m["path"]).expanduser())}
        got = paths_of_url_material(m)          # materials.py がダウンロードしたものがあれば使う
        return {"title": title, "kind": kind, "path": str(got)} if got else {"title": title, "kind": kind, "url": m["url"]}
    if is_url(doc):
        return {"title": doc, "kind": kind_of(doc) if kind_of(doc) == "image" else "pdf", "url": doc}
    p = Path(doc).expanduser()
    if not p.is_absolute() and not p.exists() and (spec_path.parent / p).exists():
        p = spec_path.parent / p              # 作業フォルダに無ければ、YAML のあるフォルダから探す
    if p.exists():
        kind = kind_of(doc)
        if kind == "pptx":
            sys.exit(f"{doc} は PowerPoint です（to_pdf.py で PDF に変換して、そのパスを doc に書く）")
        if kind not in ("pdf", "image"):
            sys.exit(f"{doc} は PDF でも画像でもありません")
        return {"title": p.name, "kind": kind, "path": str(p)}
    sys.exit(f"{doc}: 材料の id・PDF か画像のパス・URL のどれでもありません（パスなら見つかりません）")


def local_source(f: dict, d: dict, src_dir: Path):
    """切り出しに使うファイル。ローカルのものはそのまま、URL のものは fetch がダウンロードした写し。"""
    if d.get("path"):
        return Path(d["path"])
    ext = ".pdf" if d["kind"] == "pdf" else (Path(d["url"].split("?")[0]).suffix.lower() or ".png")
    return src_dir / f"fig-{f['id']}{ext}"


def cmd_list(spec, spec_path):
    n = 0
    ms = mats(spec, spec_path)
    for mid, m in ms.items():
        where = str(m.get("path") or m.get("url") or "")
        kind = kind_of(where)
        title = m.get("title") or Path(where.split("?")[0]).name
        if kind == "pdf":
            print(f"{mid}\tpdf\t{title}")
            n += 1
        elif kind == "pptx":
            print(f"{mid}\tpptx\t{title}（to_pdf.py で PDF に変換してから）")
            n += 1
    for mid, m in ms.items():
        name = Path(str(m.get("path") or m.get("url") or "").split("?")[0]).name
        for target, alt in md_images(m):
            if is_url(target) or Path(target).exists():
                print(f"{target}\timage\t{alt or Path(target).name}（{name}）")
                n += 1
            else:
                print(f"? {target}: 見つかりません（{name} が参照している画像）")
    if not n:
        print("候補がありません")


def _font(size):
    try:
        out = subprocess.run(["fc-match", "-f", "%{file}", "BIZ UDPGothic:style=Bold"],
                             capture_output=True, text=True).stdout
        return ImageFont.truetype(out, size)
    except (OSError, ValueError):
        try:
            return ImageFont.load_default(size)
        except TypeError:                      # 古い Pillow はサイズを指定できない
            return ImageFont.load_default()


def pdftoppm(args: list):
    try:
        subprocess.run(["pdftoppm", *args], check=True)
    except FileNotFoundError:
        sys.exit("pdftoppm（poppler）が無いので、PDF のページを画像に変換できません")


def contact_sheets(pdf: Path, out_prefix: Path) -> list[Path]:
    tmp = out_prefix.parent / f"{out_prefix.name}.pages"
    tmp.mkdir(exist_ok=True)
    for old in tmp.glob("*.png"):
        old.unlink()
    pdftoppm(["-r", "36", "-png", str(pdf), str(tmp / "p")])
    pages = sorted(tmp.glob("p-*.png"), key=lambda p: int(re.findall(r"\d+", p.stem)[-1]))
    font = _font(26)
    sheets = []
    for s in range(0, len(pages), PER_SHEET):
        chunk = pages[s:s + PER_SHEET]
        thumbs = []
        for p in chunk:
            im = Image.open(p).convert("RGB")
            im = im.resize((THUMB_W, max(1, int(im.height * THUMB_W / im.width))))
            thumbs.append((int(re.findall(r"\d+", p.stem)[-1]), im))
        cell_h = max(t.height for _, t in thumbs) + 34
        rows = (len(thumbs) + COLS - 1) // COLS
        sheet = Image.new("RGB", (COLS * (THUMB_W + 10) + 10, rows * cell_h + 10), "white")
        d = ImageDraw.Draw(sheet)
        for k, (no, t) in enumerate(thumbs):
            x = 10 + (k % COLS) * (THUMB_W + 10)
            y = 10 + (k // COLS) * cell_h
            d.text((x, y), f"p{no}", fill="black", font=font)
            sheet.paste(t, (x, y + 30))
            d.rectangle([x - 1, y + 29, x + t.width, y + 30 + t.height], outline="gray")
        out = Path(f"{out_prefix}.contact-{s // PER_SHEET + 1}.png")
        sheet.save(out)
        sheets.append(out)
    for p in pages:
        p.unlink()
    tmp.rmdir()
    return sheets


def cmd_fetch(spec, spec_path):
    src_dir, _ = paths(spec_path)
    src_dir.mkdir(parents=True, exist_ok=True)
    for f in spec.get("figures") or []:
        d = resolve(f["doc"], spec, spec_path)
        src = local_source(f, d, src_dir)
        if d.get("url") and not src.exists():
            # curl でダウンロードする（システムの証明書ストアとプロキシの設定をそのまま使う。
            # Python の ssl は社内プロキシの CA を厳格な検査で拒否することがある）
            try:
                r = subprocess.run(["curl", "-fsSL", "--max-time", "180", "-o", str(src), d["url"]],
                                   capture_output=True, text=True)
            except FileNotFoundError:
                sys.exit("curl が無いのでダウンロードできません（手動でダウンロードして、そのパスを doc に書く）")
            if r.returncode != 0:
                src.unlink(missing_ok=True)
                print(f"✗ {f['id']}: 取得できませんでした（{d['url']}）: {r.stderr.strip()[:200]}")
                continue
        if not src.exists():
            print(f"✗ {f['id']}: {src} がありません")
        elif d["kind"] == "image":
            print(f"{f['id']}: {d['title']} → {src}（画像。Read で確認し、必要なときだけ crop を書く）")
        elif f.get("page"):
            page = int(f["page"])
            prefix = src_dir / f"fig-{f['id']}.page-{page}"
            pdftoppm(["-r", "60", "-png", "-singlefile", "-f", str(page), "-l", str(page), str(src), str(prefix)])
            print(f"{f['id']}: {d['title']} p{page} → {prefix}.png"
                  "（Read で確認し、crop を左・上・右・下の比で書く。見出し帯・ページ番号・本文の文字を除く）")
        else:
            sheets = contact_sheets(src, src_dir / f"fig-{f['id']}")
            print(f"{f['id']}: {d['title']} → " + " ".join(str(s) for s in sheets)
                  + "（Read で確認し、絵のあるページを page に書いて fetch をやり直す。文字ばかりならその figure を削除する）")


def on_white(im: Image.Image) -> Image.Image:
    """透明部分を白にして RGB に変換する。"""
    if im.mode in ("RGBA", "LA", "P"):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, "white")
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    return im.convert("RGB")


def cmd_crop(spec, spec_path):
    src_dir, fig_dir = paths(spec_path)
    fig_dir.mkdir(parents=True, exist_ok=True)
    made = False
    for f in spec.get("figures") or []:
        d = resolve(f["doc"], spec, spec_path)
        src = local_source(f, d, src_dir)
        if not src.exists():
            print(f"✗ {f['id']}: {src} がありません（URL なら先に fetch）")
            continue
        if d["kind"] == "image":
            im = Image.open(src)
            alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
            im = im.convert("RGBA") if alpha else on_white(im)   # 透過のある画像（白地図など）は透過のまま
        else:
            if not f.get("page"):
                print(f"- {f['id']}: page が無いので処理を省略しました")
                continue
            page = int(f["page"])
            tmp = src_dir / f"fig-{f['id']}.crop"
            src_dir.mkdir(parents=True, exist_ok=True)
            pdftoppm(["-r", "200", "-png", "-singlefile", "-f", str(page), "-l", str(page), str(src), str(tmp)])
            im = Image.open(f"{tmp}.png").convert("RGB")
            Path(f"{tmp}.png").unlink()
        l, t, r, b = f.get("crop") or [0, 0, 1, 1]
        box = (int(l * im.width), int(t * im.height), int(r * im.width), int(b * im.height))
        out = fig_dir / f"{f['id']}.png"
        im.crop(box).save(out)
        print(f"{out}  ({box[2] - box[0]}×{box[3] - box[1]}px)")
        made = True
    if made:
        print("→ 生成した PNG をすべて Read で確認する（見出し帯・ページ番号・本文の文字が含まれていたら crop を修正する）")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cmd", choices=["list", "fetch", "crop"])
    ap.add_argument("spec")
    a = ap.parse_args()
    sp = Path(a.spec)
    spec = yaml.safe_load(sp.read_text(encoding="utf-8")) or {}
    {"list": lambda: cmd_list(spec, sp),
     "fetch": lambda: cmd_fetch(spec, sp),
     "crop": lambda: cmd_crop(spec, sp)}[a.cmd]()


if __name__ == "__main__":
    main()
