"""套图提交：相同几何沿用版本，只有差异才开新版本。"""

import shutil
import sys
from pathlib import Path

import ezdxf

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from drawingset import service


def make_dxf(path: Path, shift=(0, 0), extra=False, ray=False):
    doc = ezdxf.new("R2018")
    msp = doc.modelspace()
    dx, dy = shift
    msp.add_lwpolyline([(dx, dy), (100 + dx, dy), (100 + dx, 60 + dy), (dx, 60 + dy)], close=True)
    msp.add_line((10 + dx, 10 + dy), (40 + dx, 10 + dy))
    msp.add_lwpolyline([(120 + dx, dy), (200 + dx, dy), (200 + dx, 60 + dy), (120 + dx, 60 + dy)], close=True)
    msp.add_line((130 + dx, 10 + dy), (160 + dx, 10 + dy))
    msp.add_lwpolyline([(dx, 80 + dy), (100 + dx, 80 + dy), (100 + dx, 140 + dy), (dx, 140 + dy)], close=True)
    if extra:
        msp.add_line((10 + dx, 30 + dy), (70 + dx, 30 + dy))
    if ray:
        msp.add_ray((140 + dx, 20 + dy), (1, 0))
    doc.saveas(path)


def frames(shops, discs, dx=0, dy=0):
    return [
        ("A车间", "建筑", "建施-01", "一层平面图", {"xmin": dx, "ymin": dy, "xmax": 100 + dx, "ymax": 60 + dy}),
        ("A车间", "建筑", "建施-02", "立面图", {"xmin": 120 + dx, "ymin": dy, "xmax": 200 + dx, "ymax": 60 + dy}),
        ("B车间", "建筑", "建施-01", "一层平面图", {"xmin": dx, "ymin": 80 + dy, "xmax": 100 + dx, "ymax": 140 + dy}),
    ], shops, discs


def stage_frames(pid, import_id, rows, shops, discs):
    sheets = []
    for shop, disc, number, title, boundary in rows:
        sheets.append({
            "workshop_id": shops[shop],
            "discipline_id": discs[disc],
            "number": number,
            "title": title,
            "boundary": boundary,
        })
    service.stage_sheets(pid, import_id, sheets)


def versions_of(pid, number):
    tree = service.tree(pid)
    for node in tree["nodes"]:
        for child in node["disciplines"]:
            for drawing in child["drawings"]:
                if drawing["number"] == number and drawing["workshop_name"] == "A车间":
                    return drawing
    raise AssertionError(number)


def main():
    service.DATA = Path("/tmp/drawingset-snapshot-data")
    if service.DATA.exists():
        shutil.rmtree(service.DATA)
    service.DATA.mkdir(parents=True, exist_ok=True)
    project = service.create_project("套图厂", ["A车间", "B车间"], ["建筑", "结构"], "workshop")
    pid = project["id"]
    shops = {item["name"]: item["id"] for item in project["workshops"]}
    discs = {item["name"]: item["id"] for item in project["disciplines"]}

    first = Path("/tmp/drawingset-set-1.dxf")
    make_dxf(first)
    imported = service.import_file(pid, "第一套.dxf", first.read_bytes())
    rows, _, _ = frames(shops, discs)
    stage_frames(pid, imported["id"], rows, shops, discs)
    committed = service.commit_snapshot(pid, "第一套施工图", "2026-11-01", "full", True)
    assert committed["seq"] == 1, committed
    assert committed["stats"]["added"] == 3, committed["stats"]
    assert service.tree(pid)["head"]["seq"] == 1
    assert versions_of(pid, "建施-01")["current_seq"] == 1

    shifted = Path("/tmp/drawingset-set-shift.dxf")
    make_dxf(shifted, shift=(300, 0))
    imported_shift = service.import_file(pid, "平移.dxf", shifted.read_bytes())
    moved = [("A车间", "建筑", "建施-01", "一层平面图", {"xmin": 300, "ymin": 0, "xmax": 400, "ymax": 60})]
    stage_frames(pid, imported_shift["id"], moved, shops, discs)
    plan = service.plan_snapshot(pid, "patch", True)
    by_number = {(item["workshop_name"], item["number"], item["change"]) for item in plan["items"]}
    assert ("A车间", "建施-01", "unchanged") in by_number, plan["items"]
    assert plan["stats"]["carried"] == 2, plan["stats"]
    try:
        service.commit_snapshot(pid, "只有平移", "2026-11-02", "patch", True)
        raise AssertionError("没有差异时不应提交")
    except service.AppError as exc:
        assert "没有差异" in str(exc)
    assert len(versions_of(pid, "建施-01")["versions"]) == 1
    service.unstage_sheet(pid, service.list_stage(pid)["sheets"][0]["id"])

    changed = Path("/tmp/drawingset-set-2.dxf")
    make_dxf(changed, extra=True)
    imported_changed = service.import_file(pid, "第二套.dxf", changed.read_bytes())
    stage_frames(pid, imported_changed["id"], [
        ("A车间", "建筑", "建施-01", "一层平面图", {"xmin": 0, "ymin": 0, "xmax": 100, "ymax": 60}),
    ], shops, discs)
    patched = service.commit_snapshot(pid, "建施-01 增加一道墙", "2026-11-20", "patch", True)
    assert patched["seq"] == 2
    assert patched["stats"]["modified"] == 1, patched["stats"]
    assert patched["stats"]["carried"] == 2, patched["stats"]
    detail = versions_of(pid, "建施-01")
    assert sorted(item["seq"] for item in detail["versions"]) == [1, 2]
    assert detail["current_seq"] == 2
    assert versions_of(pid, "建施-02")["current_seq"] == 1
    assert len(versions_of(pid, "建施-02")["versions"]) == 1

    noisy = Path("/tmp/drawingset-set-ray.dxf")
    make_dxf(noisy, ray=True)
    imported_ray = service.import_file(pid, "读不全.dxf", noisy.read_bytes())
    stage_frames(pid, imported_ray["id"], [
        ("A车间", "建筑", "建施-02", "立面图", {"xmin": 120, "ymin": 0, "xmax": 200, "ymax": 60}),
    ], shops, discs)
    noisy_plan = service.plan_snapshot(pid, "patch", True)
    noisy_row = next(item for item in noisy_plan["items"] if item["number"] == "建施-02" and item["workshop_name"] == "A车间")
    assert noisy_row["change"] == "uncertain", noisy_row
    service.unstage_sheet(pid, service.list_stage(pid)["sheets"][0]["id"])
    assert len(versions_of(pid, "建施-02")["versions"]) == 1

    extra = Path("/tmp/drawingset-set-3.dxf")
    doc = ezdxf.new("R2018")
    msp = doc.modelspace()
    msp.add_lwpolyline([(120, 0), (200, 0), (200, 60), (120, 60)], close=True)
    msp.add_line((130, 10), (160, 10))
    msp.add_lwpolyline([(0, 200), (80, 200), (80, 260), (0, 260)], close=True)
    doc.saveas(extra)
    imported_full = service.import_file(pid, "第三套.dxf", extra.read_bytes())
    stage_frames(pid, imported_full["id"], [
        ("A车间", "建筑", "建施-02", "立面图", {"xmin": 120, "ymin": 0, "xmax": 200, "ymax": 60}),
        ("A车间", "结构", "结施-01", "基础平面图", {"xmin": 0, "ymin": 200, "xmax": 80, "ymax": 260}),
    ], shops, discs)
    full = service.commit_snapshot(pid, "第三套只留两张", "2026-11-27", "full", True)
    assert full["stats"]["unchanged"] == 1, full["stats"]
    assert full["stats"]["added"] == 1, full["stats"]
    assert full["stats"]["removed"] == 2, full["stats"]
    assert len(versions_of(pid, "建施-02")["versions"]) == 1
    assert versions_of(pid, "建施-01")["in_set"] is False

    report = service.export_cad(pid, None, None, False, "workshop")
    labels = " ".join(item["label"] for item in report["placed"])
    assert "建施-02" in labels and "V1" in labels
    assert "结施-01" in labels
    assert "建施-01" not in labels
    assert "B车间" not in labels

    history = service.export_cad(pid, shops["A车间"], discs["建筑"], True, "workshop")
    history_labels = " ".join(item["label"] for item in history["placed"])
    assert "建施-01" in history_labels and "V2" in history_labels

    snaps = service.list_snapshots(pid)["snapshots"]
    diff = service.diff_snapshots(pid, snaps[-1]["id"], snaps[0]["id"])
    diff_changes = {(item["workshop_name"], item["number"], item["change"]) for item in diff["items"]}
    assert ("A车间", "建施-02", "unchanged") in diff_changes, diff["items"]
    assert ("A车间", "结施-01", "added") in diff_changes, diff["items"]
    assert ("B车间", "建施-01", "removed") in diff_changes, diff["items"]
    print("ok", pid)


if __name__ == "__main__":
    main()
