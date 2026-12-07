#!/usr/bin/env python3
"""完成例の画像（images/kenpo.*.png）を作り直すときの道具。手順は同じフォルダの make_images.md。

<base>.pdf の 1 ページ目を、幅 1800・高さ 1272・96 色の PNG にして、このリポジトリの images/<spec の名前>.png に書く。
<base> は YAML のパスから拡張子を除いたもの（ほかのスクリプトと同じ）。作業はリポジトリの外（/tmp の下）で行い、
リポジトリにはこの道具で画像だけを取り込む。

完成例に載せる図は、examples/ で作図したもの（kenpo.sanken.pik から pikslide で描画した kenpo.sanken.png）だけ。
figures の doc が examples/ にあるファイルの名前でなければ、書かずに停止する（ほかの図を載せるなら、その図の権利を
確かめてから、この確認を変える）。

Usage:
    scripts/run ../examples/make_images.py <spec.yaml> [<spec.yaml> ...]
"""

import argparse
import subprocess
import sys
import tempfile
from pathlib import Path

import yaml
from PIL import Image

REPO = Path(__file__).resolve().parent.parent
SIZE = (1800, 1272)              # A4 横を幅 1800 にした大きさ
COLORS = 96


def import_image(spec_path: Path):
    spec = yaml.safe_load(spec_path.read_text(encoding="utf-8")) or {}
    for f in spec.get("figures") or []:
        doc = str(f.get("doc") or "")
        if "/" in doc or not (REPO / "examples" / doc).is_file():
            sys.exit(f"✗ {spec_path.name} の図 {f.get('id')}（{doc}）は、examples/ で作図した画像ではありません"
                     "（完成例には自作の図だけを載せる。取り込んでいない）")
    base = spec_path.with_suffix("")
    pdf = Path(f"{base}.pdf")
    if not pdf.exists():
        sys.exit(f"{pdf} がありません（先に render_mandala.py と to_pdf.py で作る）")
    out = REPO / "images" / f"{base.name}.png"
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["pdftoppm", "-png", "-singlefile", "-f", "1", "-l", "1", "-scale-to-x", str(SIZE[0]),
                        "-scale-to-y", str(SIZE[1]), str(pdf), f"{td}/page"], check=True)
        Image.open(f"{td}/page.png").convert("RGB").quantize(colors=COLORS).save(out, optimize=True)
    print(f"{out}（Read で確認する）")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec", nargs="+")
    a = ap.parse_args()
    for s in a.spec:
        import_image(Path(s))


if __name__ == "__main__":
    main()
