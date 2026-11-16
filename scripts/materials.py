#!/usr/bin/env python3
"""曼荼羅の材料（spec の materials[]）を <name>.build/sources/ に収集し、テキストに変換する。

材料は何でもよい。1 件ごとに次のどれかで書く:
  - {id: m1, path: 資料/会議資料1.pdf}                 ファイル（.pdf .docx .pptx .xlsx .md .txt .html）
  - {id: m2, url: https://www.example.go.jp/…/shiryo1.pdf}   Web（PDF でも HTML でも）。curl でダウンロードする
  - {id: m3, dir: 資料/}                               フォルダ（中の対応形式のファイルをすべて。id は m3-1, m3-2 …）
title を書けば一覧に表示する（無ければファイル名）。パスは ~ と、作業ディレクトリからの相対が使える。

テキストに変換する道具（あるものを使う。その場でインストールしない）:
  PDF → pdftotext -layout、Word → pandoc -t plain、PowerPoint・Excel → markitdown、HTML → pandoc -f html -t plain

出力: <name>.build/sources/<id>.<元の拡張子> と <id>.txt。標準出力に 1 件 1 行（id・文字数・ページ数・題名）。
道具が無いものは「? … が無いのでテキストに変換できません」、文字を抽出できない PDF（スキャン）は「? 文字を抽出できません」と出力する。
どちらも、ほかの方法（OCR など）で読んで <id>.txt に書く。元のファイルより新しい <id>.txt は上書きしない。

Usage:
    materials.py <spec.yaml>
"""

import argparse
import re
import shutil
import subprocess
import sys
from pathlib import Path

import yaml

EXTS = {".pdf", ".docx", ".pptx", ".xlsx", ".md", ".txt", ".html", ".htm"}


class Missing(RuntimeError):
    """テキストに変換する道具が無い（引数は道具の名前）。"""


def _run(cmd: list) -> str:
    try:
        return subprocess.run(cmd, capture_output=True, text=True, errors="replace").stdout
    except FileNotFoundError:
        raise Missing(cmd[0]) from None


def src_dir(spec_path: Path) -> Path:
    return Path(f"{spec_path.with_suffix('')}.build") / "sources"


def to_text(f: Path) -> str:
    ext = f.suffix.lower()
    if ext == ".pdf":
        return _run(["pdftotext", "-layout", str(f), "-"])
    if ext == ".docx":
        return _run(["pandoc", "-t", "plain", str(f)])
    if ext in (".pptx", ".xlsx"):
        return _run(["markitdown", str(f)])
    if ext in (".html", ".htm"):
        return _run(["pandoc", "-f", "html", "-t", "plain", str(f)])
    return f.read_text(encoding="utf-8", errors="replace")


def pages(f: Path) -> str:
    if f.suffix.lower() != ".pdf":
        return ""
    try:
        out = _run(["pdfinfo", str(f)])
    except Missing:
        return ""
    m = re.search(r"^Pages:\s+(\d+)", out, re.M)
    return f"{m.group(1)}p" if m else ""


def fetch(url: str, dest_stem: Path) -> Path:
    """curl でダウンロードする（システムの証明書ストアとプロキシの設定をそのまま使う）。拡張子は URL か Content-Type から判定する。"""
    tmp = dest_stem.with_suffix(".download")
    try:
        r = subprocess.run(["curl", "-fsSL", "--max-time", "180", "-o", str(tmp),
                            "-w", "%{content_type}", url], capture_output=True, text=True)
    except FileNotFoundError:
        raise RuntimeError("curl が無いのでダウンロードできません（手動でダウンロードして path で指定する）") from None
    if r.returncode != 0:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(r.stderr.strip()[:200])
    ext = Path(url.split("?")[0]).suffix.lower()
    if ext not in EXTS:
        ext = ".pdf" if "pdf" in r.stdout else ".html"
    out = dest_stem.with_suffix(ext)
    tmp.rename(out)
    return out


def expand(spec: dict, spec_path: Path) -> list[dict]:
    """dir を 1 ファイル 1 件に展開する。"""
    out = []
    for m in spec.get("materials") or []:
        if m.get("dir"):
            d = Path(m["dir"]).expanduser()
            if not d.is_dir():                     # 無いフォルダは、無いファイルと同じく collect() が ✗ で報告する
                out.append({"id": m["id"], "path": str(d), "title": m.get("title") or d.name})
                continue
            files = sorted(p for p in d.iterdir() if p.suffix.lower() in EXTS)
            for i, p in enumerate(files, 1):
                out.append({"id": f"{m['id']}-{i}", "path": str(p), "title": p.name})
        else:
            out.append(m)
    return out


def collect(spec: dict, spec_path: Path, quiet=False) -> dict[str, Path]:
    """materials を sources/ に収集してテキストに変換し、id → .txt のパスを返す（処理済みのものは再作成しない）。"""
    sd = src_dir(spec_path)
    sd.mkdir(parents=True, exist_ok=True)
    texts = {}
    for m in expand(spec, spec_path):
        mid = str(m["id"])
        txt = sd / f"{mid}.txt"
        try:
            if m.get("path"):
                src = Path(m["path"]).expanduser()
                if not src.exists():
                    raise RuntimeError(f"{src} がありません")
                f = sd / f"{mid}{src.suffix.lower()}"
                if not f.exists():
                    shutil.copyfile(src, f)
            elif m.get("url"):
                have = [p for p in sd.glob(f"{mid}.*") if p.suffix.lower() in EXTS and p.name != txt.name]
                f = have[0] if have else fetch(m["url"], sd / mid)
            else:
                raise RuntimeError("path・url・dir のどれも記載されていません")
            if not txt.exists() or txt.stat().st_mtime < f.stat().st_mtime:
                try:
                    txt.write_text(to_text(f), encoding="utf-8")
                except Missing as e:
                    if not txt.exists():
                        print(f"? {mid}: {e} が無いのでテキストに変換できません（ほかの方法で読み、{txt} に書く）")
                        continue
            n = len(txt.read_text(encoding="utf-8").strip())
            texts[mid] = txt
            if not quiet:
                note = f"  ? 文字を抽出できません（スキャンなら OCR などで読み、{txt} に書く）" if n < 50 else ""
                print(f"{mid}\t{n}字\t{pages(f)}\t{m.get('title') or f.name}{note}")
        except RuntimeError as e:
            print(f"✗ {mid}: {e}")
    return texts


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec")
    a = ap.parse_args()
    sp = Path(a.spec)
    spec = yaml.safe_load(sp.read_text(encoding="utf-8")) or {}
    if not spec.get("materials"):
        sys.exit("spec に materials がありません")
    collect(spec, sp)
    print(f"→ {src_dir(sp)}/<id>.txt")


if __name__ == "__main__":
    main()
