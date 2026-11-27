"""用本机 ODA File Converter 在 DWG 与 DXF 之间转换。"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

ODA = Path("/Applications/ODAFileConverter.app/Contents/MacOS/ODAFileConverter")


def to_dxf(src: Path, dest_dir: Path) -> Path:
    if src.suffix.lower() == ".dxf":
        dest_dir.mkdir(parents=True, exist_ok=True)
        target = dest_dir / (src.stem + ".dxf")
        if src.resolve() != target.resolve():
            shutil.copy2(src, target)
        return target
    return _convert(src, dest_dir, "DXF")


def to_dwg(src: Path, dest_dir: Path) -> Path:
    if src.suffix.lower() == ".dwg":
        dest_dir.mkdir(parents=True, exist_ok=True)
        target = dest_dir / src.name
        if src.resolve() != target.resolve():
            shutil.copy2(src, target)
        return target
    return _convert(src, dest_dir, "DWG")


def _convert(src: Path, dest_dir: Path, out_type: str) -> Path:
    if not ODA.exists():
        raise RuntimeError("没有找到 ODA File Converter，不能转换 DWG。")
    dest_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="oda-in-") as tmp_in, tempfile.TemporaryDirectory(prefix="oda-out-") as tmp_out:
        staged = Path(tmp_in) / src.name
        shutil.copy2(src, staged)
        proc = subprocess.run(
            [str(ODA), str(tmp_in), str(tmp_out), "ACAD2018", out_type, "0", "1", f"*.{src.suffix.lstrip('.').upper()}"],
            capture_output=True,
            text=True,
            timeout=180,
        )
        produced = list(Path(tmp_out).glob(f"*.{out_type.lower()}"))
        if not produced:
            detail = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(f"ODA 没有生成 {out_type}：{src.name} {detail}")
        target = dest_dir / produced[0].name
        shutil.copy2(produced[0], target)
        return target
