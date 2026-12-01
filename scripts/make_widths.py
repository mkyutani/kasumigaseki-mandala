#!/usr/bin/env python3
"""render_mandala.py が折り返しの見積もりに使う字幅表を、書体の TTF・OTF（TTC も可）から作成する。

書体（Regular・Bold）を fontconfig で検索し、基本多言語面の字のうち、送り幅が全角（1000/1000 em）で
ないものを、コードポイント（16 進）→ 1/1000 em の整数で記録する。表に無い字は全角として扱う
（日本語の書体では、漢字も、書体に無い字の .notdef も全角）。Bold の無い書体は Regular の字幅を使う
（PowerPoint は疑似太字で描画する）。

出力先は ${XDG_CACHE_HOME:-~/.cache}/kasumigaseki-mandala/widths/<書体名>.json（render_mandala.py が
最初に探す場所）。書体の字幅表は再配布しない（書体のライセンスによっては許されない）ので、使う環境で作成する。
BIZ UDPゴシック（SIL Open Font License 1.1）の表だけは assets/bizudp_widths.json に同梱している。
同梱の表を作り直すときは -o assets/bizudp_widths.json を付ける。

<書体名> は YAML の font: と同じ名前（PowerPoint の書体名）。fontconfig が認識する名前のどれか
（メイリオ・Meiryo のどちらでもよい）と一致すること。書体が Linux 側に無ければ、TTF・OTF・TTC を
--file で指定する（Windows の C:\\Windows\\Fonts から複写したものなど。Regular と Bold が別のファイルなら
--file を 2 回指定する）。描画にフォントは必要ない（表だけで見積もる）。

Usage:
    make_widths.py [--face <書体名>] [--file <ttf>]... [-o <json>]
"""

import argparse
import json
import subprocess
import sys
import unicodedata
from pathlib import Path

from PIL import ImageFont

sys.path.insert(0, str(Path(__file__).resolve().parent))
import render_mandala as M  # noqa: E402（字幅表の置き場所）

UNITS = 1000
REGULAR, BOLD = 80, 200            # fontconfig の weight（regular・bold）


def faces(face: str, files: list) -> list:
    """書体名に一致する (ファイル, index, weight) の列。files があればそのファイルの中から、無ければインストール済みの書体から。"""
    fmt = "%{file}\t%{index}\t%{family}\t%{weight}\t%{slant}\n"
    try:
        if files:
            out = ""
            for f in files:
                if not Path(f).is_file():
                    sys.exit(f"{f} がありません")
                out += subprocess.run(["fc-scan", "-f", fmt, f], capture_output=True, text=True).stdout
        else:
            pat = "".join("\\" + c if c in "\\-:," else c for c in face)   # fontconfig のパターンの記号を無効にする
            out = subprocess.run(["fc-list", "-f", fmt, pat], capture_output=True, text=True).stdout
    except FileNotFoundError:
        sys.exit("fontconfig（fc-list・fc-scan）がありません")
    want = face.casefold()
    found = []
    for line in out.splitlines():
        try:
            path, index, family, weight, slant = line.split("\t")
            index, weight, slant = int(index), float(weight), int(slant)
        except ValueError:           # 可変フォントの weight の範囲（[100 900]）など
            continue
        if slant or index >> 16:      # 斜体と、可変フォントの名前付きインスタンスは除く
            continue
        if want in (n.strip().casefold() for n in family.split(",")):
            found.append((path, index, weight))
    return found


def pick(found: list, face: str):
    """Regular と Bold の (ファイル, index)。Bold が無ければ None。"""
    if not found:
        sys.exit(f"{face} が見つかりません（fc-list で名前を確認する。Linux 側に無ければ --file で TTF を指定する）")
    reg = min(found, key=lambda f: abs(f[2] - REGULAR))
    bolds = [f for f in found if f[2] >= 180]
    bold = min(bolds, key=lambda f: abs(f[2] - BOLD)) if bolds else None
    return reg[:2], (bold[:2] if bold else None)


def widths(path: str, index: int) -> dict:
    f = ImageFont.truetype(path, UNITS, index=index, layout_engine=ImageFont.Layout.BASIC)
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
    ap.add_argument("--face", default=M.DEFAULT_FACE, help=f"書体名（YAML の font: と同じもの。既定 {M.DEFAULT_FACE}）")
    ap.add_argument("--file", action="append", default=[], help="書体のファイル（TTF・OTF・TTC）。Linux 側に書体が無いとき")
    ap.add_argument("-o", "--out", help="出力先（既定 ~/.cache/kasumigaseki-mandala/widths/<書体名>.json）")
    a = ap.parse_args()
    reg, bold = pick(faces(a.face, a.file), a.face)
    table = {"face": a.face, "units": UNITS,
             "files": {"regular": f"{Path(reg[0]).name}#{reg[1]}", "bold": f"{Path(bold[0]).name}#{bold[1]}" if bold else None},
             "regular": widths(*reg)}
    table["bold"] = widths(*bold) if bold else table["regular"]
    out = Path(a.out) if a.out else M.widths_path(a.face)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(table, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"{out}: Regular {len(table['regular'])} 字・Bold {len(table['bold'])} 字（ほかは全角）"
          + ("" if bold else "。Bold が無いので Regular の字幅を使う（PowerPoint は疑似太字で描画する）"))


if __name__ == "__main__":
    main()
