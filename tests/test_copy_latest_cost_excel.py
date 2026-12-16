from __future__ import annotations

import importlib.util
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch


def _load_script() -> object:
    path = Path(__file__).resolve().parents[1] / "02_成本代码" / "copy_latest_cost_excel.py"
    spec = importlib.util.spec_from_file_location("copy_latest_cost_excel", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class CopyLatestCostExcelTest(unittest.TestCase):
    def test_resolve_month_dir_supports_year_month_structure(self):
        module = _load_script()
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            month_dir = root / "2026年" / "2026年08月"
            month_dir.mkdir(parents=True)

            self.assertEqual(module.resolve_month_dir(root, "202608"), month_dir)

    def test_resolve_month_dir_keeps_flat_structure(self):
        module = _load_script()
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            month_dir = root / "1_2026年08月"
            month_dir.mkdir()

            self.assertEqual(module.resolve_month_dir(root, "202608"), month_dir)

    def test_resolve_month_dir_creates_year_month_path(self):
        module = _load_script()
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)

            self.assertEqual(
                module.resolve_month_dir(root, "202608"),
                root / "2026年" / "2026年08月",
            )

    def test_raw_dest_for_std_uses_existing_year_month_file(self):
        module = _load_script()
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            raw = root / "raw"
            month_dir = raw / "2026年" / "2026年08月"
            month_dir.mkdir(parents=True)
            raw_file = month_dir / "正鑫源项目_成本统计_202608.xlsx"
            raw_file.write_bytes(b"raw")
            std_file = root / "202608_THCC-2024-010_正鑫源项目_成本统计.xlsx"

            with (
                patch.object(module, "SRC", raw),
                patch.object(module, "canonical_project", lambda name: name),
            ):
                self.assertEqual(module.raw_dest_for_std(std_file), raw_file)


if __name__ == "__main__":
    unittest.main()
