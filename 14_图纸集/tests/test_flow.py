"""验收：目录切换不复制图纸，部分更新不影响其他图，历史可对比，按车间汇编，工程包能重开。"""

import shutil
import sys
from pathlib import Path

import ezdxf

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from drawingset import service


def make_dxf(path: Path, extra=None):
    doc = ezdxf.new("R2018")
    msp = doc.modelspace()
    # A车间建筑 建施-01
    msp.add_lwpolyline([(0, 0), (100, 0), (100, 60), (0, 60)], close=True)
    msp.add_line((10, 10), (40, 10))
    # A车间建筑 建施-02
    msp.add_lwpolyline([(120, 0), (200, 0), (200, 60), (120, 60)], close=True)
    msp.add_line((130, 10), (160, 10))
    # B车间建筑 建施-01
    msp.add_lwpolyline([(0, 80), (100, 80), (100, 140), (0, 140)], close=True)
    if extra:
        extra(msp)
    doc.saveas(path)


def main():
    service.DATA = Path("/tmp/drawingset-test-data")
    if service.DATA.exists():
        shutil.rmtree(service.DATA)
    service.DATA.mkdir(parents=True, exist_ok=True)
    project = service.create_project("样例厂", ["A车间", "B车间"], ["建筑", "结构"], "workshop")
    pid = project["id"]
    shops = {item["name"]: item["id"] for item in project["workshops"]}
    discs = {item["name"]: item["id"] for item in project["disciplines"]}

    dxf = Path("/tmp/drawingset-sample.dxf")
    make_dxf(dxf)
    imported = service.import_file(pid, "全厂建筑.dxf", dxf.read_bytes())
    frames = [
        ("A车间", "建筑", "建施-01", "一层平面图", {"xmin": 0, "ymin": 0, "xmax": 100, "ymax": 60}),
        ("A车间", "建筑", "建施-02", "立面图", {"xmin": 120, "ymin": 0, "xmax": 200, "ymax": 60}),
        ("B车间", "建筑", "建施-01", "一层平面图", {"xmin": 0, "ymin": 80, "xmax": 100, "ymax": 140}),
    ]
    sheets = []
    for shop, disc, number, title, boundary in frames:
        sheets.append({
            "workshop_id": shops[shop],
            "discipline_id": discs[disc],
            "number": number,
            "title": title,
            "boundary": boundary,
            "received_on": "2026-11-01",
            "batch": "第一批",
        })
    registered = service.register_sheets(pid, imported["id"], sheets)
    assert len(registered["sheets"]) == 3
    ids = {item["drawing_id"] for item in registered["sheets"]}
    assert len(ids) == 3

    by_shop = service.tree(pid, "workshop")
    by_disc = service.tree(pid, "discipline")
    assert by_shop["drawing_count"] == 3
    assert by_disc["drawing_count"] == 3

    # 只更新 A车间 建施-01
    dxf2 = Path("/tmp/drawingset-sample-v2.dxf")
    def extra(msp):
        msp.add_line((10, 30), (70, 30))
    make_dxf(dxf2, extra)
    imported2 = service.import_file(pid, "全厂建筑-修订.dxf", dxf2.read_bytes())
    updated = service.register_sheets(pid, imported2["id"], [{
        "workshop_id": shops["A车间"],
        "discipline_id": discs["建筑"],
        "number": "建施-01",
        "title": "一层平面图",
        "boundary": {"xmin": 0, "ymin": 0, "xmax": 100, "ymax": 60},
        "received_on": "2026-11-20",
        "batch": "第二批",
        "note": "增加一道墙",
    }])
    assert updated["sheets"][0]["seq"] == 2
    detail = service.drawing_detail(pid, updated["sheets"][0]["drawing_id"])
    assert [item["seq"] for item in detail["versions"]] == [2, 1]
    assert detail["versions"][0]["is_current"] == 1
    other = [item for item in service.tree(pid)["nodes"][0]["disciplines"][0]["drawings"] if item["number"] == "建施-02"][0]
    assert other["current_seq"] == 1

    old = detail["versions"][1]["id"]
    new = detail["versions"][0]["id"]
    compared = service.compare_versions(pid, old, new, {}, False, 0.35)
    assert compared["kind"] == "cad"
    assert compared["stats"]["added"] >= 1, compared["stats"]

    # 管理修正不产生版本
    service.correct_drawing(pid, detail["id"], {"title": "一层平面图（更正）"})
    detail = service.drawing_detail(pid, detail["id"])
    assert len(detail["versions"]) == 2
    assert any(item["action"] == "admin_fix" for item in detail["audit"])

    report = service.export_cad(pid, shops["A车间"], None, False, "workshop")
    assert report["dwg"]
    assert Path(service.project_dir(pid) / report["dwg"]).stat().st_size > 1000
    assert len(report["placed"]) == 2  # 建施-01 V2 与 建施-02 V1
    placed_labels = " ".join(item["label"] for item in report["placed"])
    assert "建施-01" in placed_labels and "V2" in placed_labels
    assert "建施-02" in placed_labels and "V1" in placed_labels
    assert "B车间" not in placed_labels

    history = service.export_cad(pid, shops["A车间"], discs["建筑"], True, "workshop")
    assert len(history["placed"]) == 3  # 01 的 V1 V2，02 的 V1

    import pymupdf
    pdf_path = Path("/tmp/drawingset-sample.pdf")
    pdf = pymupdf.open()
    page = pdf.new_page()
    page.insert_text((72, 72), "建施-02")
    pdf.save(pdf_path)
    pdf.close()
    imported_pdf = service.import_file(pid, "立面图.pdf", pdf_path.read_bytes())
    current_02 = next(item for item in other["versions"] if item["is_current"])
    attached = service.register_sheets(pid, imported_pdf["id"], [{
        "workshop_id": shops["A车间"],
        "discipline_id": discs["建筑"],
        "number": "建施-02",
        "title": "立面图",
        "page_index": 0,
        "attach_version_id": current_02["id"],
        "confirm_same_version": True,
    }])
    assert attached["sheets"][0]["action"] == "attach"
    booklet = service.export_pdf(pid, shops["A车间"], None, False, "workshop")
    assert Path(booklet["path"]).stat().st_size > 1000
    assert "建施-01" in " ".join(booklet["missing"])

    package = service.export_package(pid, False)
    raw = package.read_bytes()
    shutil.rmtree(service.project_dir(pid))
    reopened = service.import_package(raw)
    assert reopened["name"] == "样例厂"
    again = service.tree(reopened["id"])
    assert again["drawing_count"] == 3
    print("ok", reopened["id"])


if __name__ == "__main__":
    main()
