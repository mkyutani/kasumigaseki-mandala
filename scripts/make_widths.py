#!/usr/bin/env python3
"""render_mandala.py が折り返しの見積もりに使う字幅表（assets/bizudp_widths.json）を作成する。

BIZ UDPゴシック（Regular・Bold）の TTF を fc-match で検索し、基本多言語面の字のうち、送り幅が
全角（1000/1000 em）でないものを、コードポイント（16 進）→ 1/1000 em の整数で記録する。
表に無い字は全角として扱う（このフォントでは、漢字も、フォントに無い字の .notdef も全角）。

描画にフォントは必要ない（表だけで見積もる）。フォントの版が変更されたときに、フォントをインストールした環境で再作成する。

Usage:
    make_widths.py [-o <json>]
"""

import argparse
import json
import subprocess
import sys
import unicodedata
from pathlib import Path

from PIL import ImageFont

FACE = "BIZ UDPゴシック"
UNITS = 1000
OUT = Path(__file__).resolve().parent.parent / "assets" / "bizudp_widths.json"


def font_path(style: str) -> str:
    try:
        out = subprocess.run(["fc-match", "-f", "%{file}", f"{FACE}:style={style}"],
                             capture_output=True, text=True).stdout
    except FileNotFoundError:
        sys.exit("fc-match（fontconfig）がありません")
    if "BIZUDP" not in out:
        sys.exit(f"{FACE} {style} の TTF が見つかりません（{out or '出力なし'}）")
    return out


def widths(style: str) -> dict:
    f = ImageFont.truetype(font_path(style), UNITS, layout_engine=ImageFont.Layout.BASIC)
    d = {}
    for c in range(0x20, 0x10000):
        if unicodedata.category(chr(c)) in ("Cc", "Cs", "Co", "Cn"):
            continue
        w = round(f.getlength(chr(c)))
        if w != UNITS:
            d[f"{c:04X}"] = w
    return d


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("-o", "--out", default=str(OUT))
    a = ap.parse_args()
    table = {"face": FACE, "units": UNITS, "regular": widths("Regular"), "bold": widths("Bold")}
    out = Path(a.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(table, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"{out}: Regular {len(table['regular'])} 字・Bold {len(table['bold'])} 字（ほかは全角）")


if __name__ == "__main__":
    main()
