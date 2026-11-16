"""PowerPoint（Windows）を WSL から COM で操作する（render_mandala.py の行数の実測と、to_pdf.py の PDF 出力）。

使えるのは WSL で powershell.exe と wslpath があり、PowerPoint がインストールされているときだけ。
使えなければ available() が False を返し、呼び出し側は PowerPoint 無しで処理を継続する。
"""

import shutil
import subprocess
from functools import lru_cache
from pathlib import Path

HERE = Path(__file__).resolve().parent


@lru_cache(maxsize=1)
def available() -> bool:
    if not (shutil.which("powershell.exe") and shutil.which("wslpath")):
        return False
    try:
        return subprocess.run(["powershell.exe", "-NoProfile", "-Command", "exit"],
                              capture_output=True, timeout=60).returncode == 0
    except (OSError, subprocess.TimeoutExpired):
        return False


def winpath(p: Path) -> str:
    """Windows のパス。まだ存在しないファイル（出力先）は、存在する親ディレクトリのパスから生成する。"""
    p = p.resolve()
    if not p.exists():
        return winpath(p.parent) + "\\" + p.name
    return subprocess.run(["wslpath", "-w", str(p)], capture_output=True, text=True).stdout.strip()


def run_ps1(name: str, timeout: int = 600, **params) -> subprocess.CompletedProcess:
    """scripts/<name> を powershell.exe で実行する。Path の引数は Windows のパスに変換して渡す。"""
    args = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", winpath(HERE / name)]
    for k, v in params.items():
        args += [f"-{k}", winpath(v) if isinstance(v, Path) else str(v)]
    return subprocess.run(args, capture_output=True, text=True, errors="replace", timeout=timeout)
