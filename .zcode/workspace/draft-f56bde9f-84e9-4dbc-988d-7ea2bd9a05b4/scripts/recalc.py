"""Hard-recalculate a workbook copy with LibreOffice (launcher `recalc`).

Usage: recalc.py <in.xlsx> <out.xlsx>
Copies <in.xlsx> to <out.xlsx> (ASCII path recommended), runs the managed launcher
recalc macro in place on the copy and leaves the recalculated file at <out.xlsx>.
"""
import shutil
import subprocess
import sys
from pathlib import Path

LAUNCHER = Path.home() / ".zcode/cli/plugins/cache/zcode-plugins-official/spreadsheets/0.2.10/scripts/zcode_libreoffice.py"


def recalc(src: Path, dst: Path, timeout: int = 900) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src, dst)
    cmd = [sys.executable, str(LAUNCHER), "recalc", "--timeout", str(timeout), str(dst.resolve())]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout + 60)
    tail = ((res.stdout or "") + (res.stderr or "")).strip().splitlines()[-3:]
    if res.returncode != 0 or not dst.exists():
        raise RuntimeError(f"recalc failed rc={res.returncode}, stdout={res.stdout!r}, stderr={res.stderr!r}: {tail}")
    return dst


if __name__ == "__main__":
    recalc(Path(sys.argv[1]), Path(sys.argv[2]))
    print("ok")
