#!/usr/bin/env python3
"""完成例の画像（images/seicho_senryaku.*.png）を作り直すときの道具。手順は同じフォルダの make_images.md。

  blank  <spec.yaml>   picture の図（<base>.figures/<id>.png。figures.py crop で切り出したもの）を、同じ大きさの枠に置き換える。
                       元資料の写真の権利に配慮して、公開する画像には図を載せないため。
                       枠は中が透明で、縁は灰色（140,140,140）、太さは図の短い辺の 1.2%（四捨五入、最小 3px）
  import <spec.yaml>   <base>.pdf の 1 ページ目を、幅 1800・高さ 1272・96 色の PNG にして、このリポジトリの
                       images/<spec の名前>.png に書く。figures[] の図が 1 つでも枠でなければ、書かずに停止する

<base> は YAML のパスから拡張子を除いたもの（ほかのスクリプトと同じ）。作業はリポジトリの外（/tmp の下）で行い、
リポジトリには import で画像だけを取り込む。

Usage:
    scripts/run ../examples/make_images.py blank <spec.yaml>
    scripts/run ../examples/make_images.py import <spec.yaml>
"""

import argparse
import subprocess
import sys
import tempfile
from pathlib import Path

import yaml
from PIL import Image, ImageDraw

REPO = Path(__file__).resolve().parent.parent
GRAY = (140, 140, 140, 255)
SIZE = (1800, 1272)              # A4 横を幅 1800 にした大きさ
COLORS = 96


def figure_paths(spec_path: Path) -> list:
    spec = yaml.safe_load(spec_path.read_text(encoding="utf-8")) or {}
    fig_dir = Path(f"{spec_path.with_suffix('')}.figures")
    return [fig_dir / f"{f['id']}.png" for f in spec.get("figures") or []]


def frame(size) -> Image.Image:
    w, h = size
    bw = max(3, round(min(w, h) * 0.012))
    im = Image.new("RGBA", size, (0, 0, 0, 0))
    ImageDraw.Draw(im).rectangle((0, 0, w - 1, h - 1), outline=GRAY, width=bw)
    return im


def is_frame(path: Path) -> bool:
    """中が透明で、縁が灰色だけの画像か。"""
    colors = Image.open(path).convert("RGBA").getcolors(maxcolors=16)
    return bool(colors) and all(c[3] == 0 or c == GRAY for _, c in colors)


def cmd_blank(spec_path: Path):
    paths = figure_paths(spec_path)
    missing = [p for p in paths if not p.exists()]
    if missing:
        sys.exit(f"{missing[0]} がありません（先に figures.py crop で切り出す）")
    for p in paths:
        with Image.open(p) as im:
            size = im.size
        frame(size).save(p)
        print(f"{p}  ({size[0]}×{size[1]}px の枠)")


def cmd_import(spec_path: Path):
    base = spec_path.with_suffix("")
    pdf = Path(f"{base}.pdf")
    if not pdf.exists():
        sys.exit(f"{pdf} がありません（先に render_mandala.py と to_pdf.py で作る）")
    bad = [p for p in figure_paths(spec_path) if not p.exists() or not is_frame(p)]
    if bad:
        sys.exit(f"✗ 図が枠になっていません: {', '.join(p.name for p in bad)}（blank で枠に置き換え、描画し直す。取り込んでいない）")
    out = REPO / "images" / f"{base.name}.png"
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["pdftoppm", "-png", "-singlefile", "-f", "1", "-l", "1", "-scale-to-x", str(SIZE[0]),
                        "-scale-to-y", str(SIZE[1]), str(pdf), f"{td}/page"], check=True)
        Image.open(f"{td}/page.png").convert("RGB").quantize(colors=COLORS).save(out, optimize=True)
    print(f"{out}（Read で確認する）")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cmd", choices=["blank", "import"])
    ap.add_argument("spec")
    a = ap.parse_args()
    {"blank": cmd_blank, "import": cmd_import}[a.cmd](Path(a.spec))


if __name__ == "__main__":
    main()
