#!/usr/bin/env python3
"""PPTX を PDF に変換する（描画した曼荼羅の確認と、PowerPoint の材料から図を抽出するときに使う）。

PowerPoint が使えれば（WSL から COM。powerpoint.py）PowerPoint で、無ければ LibreOffice（soffice）で出力する。
LibreOffice は、曼荼羅の書体（既定 BIZ UDPゴシック）がインストールされていなければ代替フォントで描画するので、折り返しが PowerPoint と異なることがある。
どちらも無ければ停止する。

--png を付けると、確認用に 1 ページ目を <stem>.build/review/page.png（250dpi）にも書き出す（pdftoppm）。

Usage:
    to_pdf.py <in.pptx> [<out.pdf>] [--png]   # <out.pdf> を省略したら <in> と同じ場所の <stem>.pdf
"""

import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import powerpoint as PP  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("out", nargs="?")
    ap.add_argument("--png", action="store_true", help="確認用の PNG も <stem>.build/review/page.png に書き出す")
    a = ap.parse_args()
    src = Path(a.pptx).expanduser()
    if not src.exists():
        sys.exit(f"{src} がありません")
    out = Path(a.out).expanduser() if a.out else src.with_suffix(".pdf")
    out.parent.mkdir(parents=True, exist_ok=True)

    if not convert(src, out):
        print(f"{out}（LibreOffice。曼荼羅の書体が無いと代替フォントで表示され、折り返しが PowerPoint と異なる。"
              "淡い色の領域も濃い灰色で表示される。文字のはみ出しは描画の報告（✗・?）で判断し、"
              "ここでは図・線・配置だけを確認する）")
    if a.png:
        review(src, out)


def convert(src: Path, out: Path) -> bool:
    """PDF に変換する。PowerPoint で出力したら True、LibreOffice なら False。どちらも無ければ停止する。"""
    if PP.available():
        try:
            r = PP.run_ps1("export_pdf.ps1", Path=src, OutPath=out)
            if r.returncode == 0 and out.exists():
                print(f"{out}（PowerPoint）")
                return True
            print(f"? PowerPoint で出力できませんでした: {r.stderr.strip()[:200]}")
        except subprocess.TimeoutExpired:
            print("? PowerPoint の処理が時間内に完了しませんでした")

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        sys.exit("PowerPoint も LibreOffice（soffice）も無いので、PDF に変換できません"
                 "（描画の報告だけで判断し、目視で確認していないことを報告に記載する）")
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", td, str(src)],
                           capture_output=True, text=True, errors="replace", timeout=300)
        made = Path(td) / f"{src.stem}.pdf"
        if not made.exists():
            sys.exit(f"LibreOffice で出力できませんでした: {(r.stderr or r.stdout).strip()[:200]}")
        shutil.move(str(made), out)
    return False


def review(src: Path, pdf: Path):
    """確認用の PNG（1 ページ目、250dpi）を <stem>.build/review/page.png に書き出す。"""
    d = src.parent / f"{src.stem}.build" / "review"
    d.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run(["pdftoppm", "-r", "250", "-png", "-singlefile", "-f", "1", "-l", "1",
                        str(pdf), str(d / "page")], check=True)
    except (FileNotFoundError, subprocess.CalledProcessError):
        print(f"? PNG を書き出せませんでした（pdftoppm が無い）。{pdf} を Read で pages: \"1\" を指定して確認する")
        return
    print(f"{d / 'page.png'}（Read で確認する）")


if __name__ == "__main__":
    main()
