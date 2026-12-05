#!/usr/bin/env python3
"""สร้างไฟล์ database (Excel Table) สำหรับ Web App

ใช้งาน:
  # ไฟล์ database ว่าง (มีแต่หัวตาราง)
  python3 tools/build_db.py --out web/db/ConstructionTimelineDB.xlsx

  # ไฟล์ database พร้อมข้อมูลเดิมจาก template Construction timeline tracker
  python3 tools/build_db.py --template Construction_timeline_tracker.xlsx --out ConstructionTimelineDB_seed.xlsx

ต้องติดตั้ง openpyxl:  pip install openpyxl
"""
import argparse
import datetime as dt
import json
import pathlib
import uuid

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = pathlib.Path(__file__).resolve().parent.parent
SCHEMA = json.loads((ROOT / "web" / "schema.json").read_text(encoding="utf-8"))
FIELDS = SCHEMA["fields"]
EXCEL_EPOCH = dt.datetime(1899, 12, 30)

FORMATS = {"date": "yyyy-mm-dd", "percent": "0.0%", "number": "#,##0.00"}


def to_date(v):
    """คืนค่า datetime / 'N/A' / None"""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        return EXCEL_EPOCH + dt.timedelta(days=float(v)) if v > 0 else None
    s = str(v).strip()
    if s.upper() in ("N/A", "NA", "-"):
        return "N/A"
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%b-%y"):
        try:
            return dt.datetime.strptime(s, fmt)
        except ValueError:
            pass
    return s


def is_date(v):
    return isinstance(v, dt.datetime)


def first_date(*vals):
    for v in vals:
        if is_date(v):
            return v
    return None


def compute(r):
    """ตรรกะเดียวกับสูตรใน template (และ web/js/compute.js)"""
    def num(k):
        v = r.get(k)
        return v if isinstance(v, (int, float)) else 0

    r["capex_approved"] = num("capex_sf_approved") + num("capex_mall_impr_approved") + num("capex_mall_ext_approved")
    r["capex_actual"] = sum(num(f"capex_actual_y{y}") for y in range(26, 30))

    base = first_date(r.get("sf_ric_a"), r.get("sf_ric_p"), r.get("sf_ric_t"))
    r["final_layout_t"] = base + dt.timedelta(days=30) if base else None
    r["perspective_t"] = r["final_layout_t"]
    base = first_date(r.get("final_layout_a"), r.get("final_layout_p"), r.get("final_layout_t"))
    r["phasing_t"] = base + dt.timedelta(days=15) if base else None

    go = first_date(r.get("go_a"), r.get("go_p"), r.get("go_t"))
    r["target_go"] = go.year if go else None
    ric = r.get("mall_ric_a")
    r["approve"] = "Approved" if is_date(ric) and ric <= dt.datetime.now() else "No"

    status = ""
    for st, keys in [("GO", ["go_a"]), ("Constart", ["mall_impr_start_a", "mall_ext_start_a", "sf_start_a"]),
                     ("Bidding", ["bid_main_a"]), ("Pre-cons", ["phasing_a"]),
                     ("RIC Approved", ["mall_ric_a"]), ("Study", ["study_a"])]:
        if any(is_date(r.get(k)) for k in keys):
            status = st
            break
    r["status"] = status
    return r


def read_template(path):
    wb = load_workbook(path, data_only=True)
    ws = wb["Construction Timeline - Tracker"]
    rows = []
    for row in range(5, ws.max_row + 1):
        name = ws[f"C{row}"].value
        if name in (None, ""):
            continue
        r = {}
        for f in FIELDS:
            if "col" not in f or f["type"] == "computed":
                continue
            v = ws.cell(row=row, column=column_index_from_string(f["col"])).value
            if f["type"] == "date":
                v = to_date(v)
            elif isinstance(v, str):
                v = v.strip() or None
            r[f["key"]] = v
        r["id"] = str(uuid.uuid4())
        r["updated_at"] = dt.datetime.now().replace(microsecond=0).isoformat()
        r["updated_by"] = "import"
        rows.append(compute(r))
    return rows


def build(rows, out):
    wb = Workbook()
    ws = wb.active
    ws.title = SCHEMA["worksheet"]
    headers = [f["header"] for f in FIELDS]
    ws.append(headers)
    for r in rows:
        ws.append([r.get(f["key"]) for f in FIELDS])
    n = max(len(rows), 1)  # ตารางต้องมีอย่างน้อย 1 แถว
    last = get_column_letter(len(FIELDS))

    for i, f in enumerate(FIELDS, start=1):
        letter = get_column_letter(i)
        fmt = FORMATS.get(f.get("format") or f["type"])
        if f["key"] == "target_go":
            fmt = "0"
        if f["type"] == "meta":
            fmt = "@"  # เก็บเป็นข้อความ (กัน Excel แปลง ID/วันที่แก้ไขเป็นตัวเลข)
        ws.column_dimensions[letter].width = 14 if f["type"] == "date" else 18
        if f["key"] in ("store_name", "remark", "id"):
            ws.column_dimensions[letter].width = 36
        if fmt:
            for row in range(2, n + 2 + 500):  # จัดรูปแบบเผื่อแถวที่เพิ่มในอนาคต
                ws.cell(row=row, column=i).number_format = fmt
        h = ws.cell(row=1, column=i)
        h.alignment = Alignment(wrap_text=True, vertical="center")
        h.font = Font(bold=True, color="FFFFFF")
    ws.row_dimensions[1].height = 42
    ws.freeze_panes = "C2"

    table = Table(displayName=SCHEMA["table"], ref=f"A1:{last}{n + 1}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)

    info = wb.create_sheet("README")
    for line in [
        "ไฟล์นี้คือ database ของ Construction Timeline Web App",
        f"ข้อมูลอยู่ในชีต '{SCHEMA['worksheet']}' ตาราง (Excel Table) ชื่อ '{SCHEMA['table']}'",
        "ห้ามเปลี่ยนชื่อตาราง ชื่อชีต หรือหัวคอลัมน์ เพราะ Web App ใช้ชื่อหัวคอลัมน์ในการอ่าน/เขียนข้อมูล",
        "ห้ามแก้ไขคอลัมน์ ID",
        "ค่าในคอลัมน์ Status / Target GO / Approve ? / Approved CAPEX / Actual CAPEX และ Target ที่เป็นสูตร จะคำนวณใหม่ทุกครั้งที่บันทึกจาก Web App",
        "สามารถเรียงลำดับ / Filter ได้ตามปกติ",
    ]:
        info.append([line])
    info.column_dimensions["A"].width = 120
    info["A1"].font = Font(bold=True, size=14)
    wb.save(out)
    print(f"saved {out} ({len(rows)} rows, {len(FIELDS)} columns)")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", help="ไฟล์ Construction timeline tracker เดิม (ถ้าต้องการนำข้อมูลเข้า)")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    build(read_template(a.template) if a.template else [], a.out)
