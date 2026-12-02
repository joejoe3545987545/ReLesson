#!/usr/bin/env python
"""把 lesson.py 打包成桌面应用用的 sidecar（PyInstaller 单文件）。

用法：
  python scripts/build-sidecar.py            # 产物在仓库根 dist-backend/
  python scripts/build-sidecar.py --outdir build/backend
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
DESKTOP = HERE.parent
REPO = DESKTOP.parent
ENTRY = REPO / "lesson.py"
NAME = "relesson-backend"


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--outdir", default=str(REPO / "dist-backend"))
    args = parser.parse_args()

    if not ENTRY.is_file():
        print(f"找不到 {ENTRY}", file=sys.stderr)
        return 1

    target = Path(args.outdir)
    work = DESKTOP / "build" / "pyinstaller"
    if work.exists():
        shutil.rmtree(work)
    work.mkdir(parents=True, exist_ok=True)
    target.mkdir(parents=True, exist_ok=True)

    command = [
        sys.executable, "-m", "PyInstaller",
        "--onefile", "--noconfirm", "--clean",
        "--name", NAME,
        "--distpath", str(target),
        "--workpath", str(work),
        "--specpath", str(work),
        "--hidden-import", "openpyxl",
        "--hidden-import", "openpyxl.styles",
        "--hidden-import", "openpyxl.utils",
        "--collect-submodules", "openpyxl",
        str(ENTRY),
    ]
    print(" ".join(command))
    result = subprocess.run(command, cwd=str(DESKTOP))
    if result.returncode != 0:
        return result.returncode

    produced = target / (NAME + (".exe" if sys.platform == "win32" else ""))
    if sys.platform == "darwin":
        # Apple Silicon 上未签名的二进制会被系统直接杀掉；先做 ad-hoc 签名，
        # 这样冒烟测试能跑，electron-builder 打包时还会用 mac.binaries 再签一次。
        print("codesign (ad-hoc):", produced)
        for args in (
            ["codesign", "--force", "--sign", "-", "--timestamp=none", str(produced)],
            ["codesign", "--verify", "--strict", str(produced)],
        ):
            done = subprocess.run(args)
            if done.returncode != 0:
                return done.returncode
    print(f"sidecar: {produced} ({produced.stat().st_size / 1024 / 1024:.1f} MB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
