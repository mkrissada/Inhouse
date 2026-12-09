import os
import re
from datetime import datetime
import openpyxl
from db import (
    get_conn, init_db, seed_default_unit_rates, seed_default_committees,
    normalize_agency, get_agency_full_name, calculate_boq_item_total
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REFERENCE_DIR = os.path.join(BASE_DIR, "reference")
IH28_EXCEL = (
    os.path.join(REFERENCE_DIR, "รายการใบสั่งงาน Ih-28.xlsx")
    if os.path.exists(os.path.join(REFERENCE_DIR, "รายการใบสั่งงาน Ih-28.xlsx"))
    else os.path.join(BASE_DIR, "รายการใบสั่งงาน Ih-28.xlsx")
)
UPLOADED_DIR = r"C:\Users\Administrator\.gemini\antigravity\brain\af723f98-7518-4738-b865-86bfc11b8358\.user_uploaded"
IH27_RO_EXCEL = os.path.join(UPLOADED_DIR, "media_1795416265892_b2e2c2bb.xlsx")

# Mapping of valuation Excel files (Period 1..11) in uploaded dir
VALUATION_FILES = [
    (1, "media_1795416544749_83d3e422.xlsx"),
    (2, "media_1795416544797_1575c78c.xlsx"),
    (3, "media_1795416544820_ee10c24e.xlsx"),
    (4, "media_1795416544910_9d0a5d16.xlsx"),
    (5, "media_1795416544838_8505c810.xlsx"),
    (6, "media_1795416544861_544c7624.xlsx"),
    (7, "media_1795416544906_eecabb3c.xlsx"),
    (8, "media_1795416544906_86957454.xlsx"),
    (9, "media_1795416544868_c17b84d9.xlsx"),
    (10, "media_1795416544912_fada5503.xlsx"),
    (11, "media_1795416544871_2b9153c2.xlsx"),
]


def to_iso_date(val):
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str) and len(val) >= 10:
        return val[:10]
    return ""


def parse_title_and_project(desc, work_group):
    if not desc:
        return ("", "")
    text = desc.strip()
    prefixes = [
        "ร่วมออกแบบรายละเอียดงานระบบทางวิศวกรรม",
        "ร่วมออกแบบรายละเอียด",
        "ร่วมปรับปรุงแบบรายละเอียดงานระบบทางวิศวกรรม",
        "ร่วมปรับปรุงแบบรายละเอียด",
        "ร่วมออกแบบเบื้องต้น",
        "ร่วมปรับปรุงแบบเบื้องต้น",
        "ร่วมออกแบบและศึกษาความเหมาะสม",
        "สำรวจจัดทำแผนที่ภูมิประเทศ",
        "สำรวจแผนที่ภูมิประเทศ",
        "ตรวจสอบค่าพิกัด",
        "จัดทำและพิมพ์แผนที่ภูมิประเทศ",
        "จัดทำและพิมพ์แบบรายละเอียด",
        "จัดทำและพิมพ์",
        "จัดพิมพ์แบบรายละเอียด",
        "จัดทำแผนที่ภาพถ่ายทางอากาศพร้อมครอบระวาง",
        "จัดทำแผนที่ภาพถ่ายทางอากาศ",
        "จัดทำแผนที่",
        "เขียนแบบเพิ่มเติม",
        "เขียนแบบแก้ไข",
        "เขียนแบบรายละเอียด",
    ]
    for pref in prefixes:
        if text.startswith(pref):
            rest = text[len(pref):].strip()
            return (pref, rest or text)
    return (work_group, text)


def extract_ro_int(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return int(val)
    m = re.search(r"(\d+)", str(val))
    return int(m.group(1)) if m else None


def load_valuation_history():
    """Returns dict[(work_group, ro_no, period_no)] -> cumulative value up to that period,
    plus dict[(work_group, ro_no)] -> list of BOQ detail tuples from earliest valuation appearance."""
    cum_vals = {}  # (wg, ro_no, pno) -> float
    boq_details = {}  # (wg, ro_no) -> list of (item_name, qty, unit, unit_price, inhouse_factor, base_fee, calc_type, total)

    for pno, fname in VALUATION_FILES:
        fpath = os.path.join(UPLOADED_DIR, fname)
        if not os.path.exists(fpath):
            continue
        wb = openpyxl.load_workbook(fpath, data_only=True)

        # DSN
        if "dsn" in wb.sheetnames:
            ws = wb["dsn"]
            for r in range(6, ws.max_row + 1):
                ro_no = extract_ro_int(ws.cell(r, 2).value)
                if ro_no is None:
                    continue
                ih_val = float(ws.cell(r, 38).value or 0)
                pct = float(ws.cell(r, 5).value or 0)
                cum_vals[("DSN", ro_no, pno)] = ih_val
                if pno == 1 and ("DSN", ro_no) not in boq_details:
                    items = []
                    raw_total = float(ws.cell(r, 37).value or 0)
                    factor = round(ih_val / raw_total, 4) if raw_total > 0 else 0.60
                    q_road_detail = float(ws.cell(r, 19).value or 0)
                    q_land = float(ws.cell(r, 21).value or 0)
                    q_bldg = float(ws.cell(r, 36).value or 0)
                    if q_road_detail > 0:
                        items.append(("ออกแบบถนน รายละเอียด (หลังหักสำรวจ 10%)", q_road_detail, "กม.", 757830.0, factor, 0.0, "standard"))
                    if q_land > 0:
                        items.append(("ออกแบบปรับปรุงภูมิทัศน์", q_land, "กม.", 45500.0, factor, 0.0, "standard"))
                    if q_bldg > 0:
                        items.append(("ออกแบบงานระบบภายในอาคาร (ตามมูลค่าประเมิน)", 1.0, "งาน", q_bldg, factor, 0.0, "standard"))
                    if items:
                        boq_details[("DSN", ro_no)] = items

        # SVY
        if "svy" in wb.sheetnames:
            ws = wb["svy"]
            for r in range(7, ws.max_row + 1):
                ro_no = extract_ro_int(ws.cell(r, 2).value)
                if ro_no is None:
                    continue
                val = float(ws.cell(r, 21).value or 0)
                cum_vals[("SVY", ro_no, pno)] = val
                if pno == 1 and ("SVY", ro_no) not in boq_details:
                    items = []
                    q_area = float(ws.cell(r, 6).value or 0)
                    q_gt40 = float(ws.cell(r, 8).value or 0)
                    q_20_40 = float(ws.cell(r, 10).value or 0)
                    q_lt20 = float(ws.cell(r, 12).value or 0)
                    q_lvl = float(ws.cell(r, 15).value or 0)
                    q_mc = float(ws.cell(r, 17).value or 0)
                    q_gc = float(ws.cell(r, 19).value or 0)
                    raw_sum = (
                        float(ws.cell(r, 7).value or 0)
                        + float(ws.cell(r, 9).value or 0)
                        + float(ws.cell(r, 11).value or 0)
                        + float(ws.cell(r, 13).value or 0)
                        + float(ws.cell(r, 16).value or 0)
                        + float(ws.cell(r, 18).value or 0)
                        + float(ws.cell(r, 20).value or 0)
                    )
                    factor = round(val / raw_sum, 4) if raw_sum > 0 and val < raw_sum * 0.99 else 1.0
                    # If RO 16 (ดินแดง) had 15% in Period 1 while valuation put 201,082.5 -> set full estimate appropriately later
                    if q_area > 0:
                        items.append(("สำรวจพื้นที่ภูมิประเทศ (คิดแบบขั้นบันไดตามไร่)", q_area, "ไร่", 880.0, factor, 7030.0, "svy_area_tiered"))
                    if q_gt40 > 0:
                        items.append(("สำรวจความยาวถนน เขตทาง > 40 ม.", q_gt40, "กม.", 134720.0, factor, 0.0, "standard"))
                    if q_20_40 > 0:
                        items.append(("สำรวจความยาวถนน เขตทาง 20-40 ม.", q_20_40, "กม.", 107780.0, factor, 0.0, "standard"))
                    if q_lt20 > 0:
                        items.append(("สำรวจความยาวถนน เขตทาง < 20 ม.", q_lt20, "กม.", 80830.0, factor, 0.0, "standard"))
                    if q_lvl > 0:
                        items.append(("สำรวจระดับ - รูปตัด", q_lvl, "กม.", 60040.0, factor, 0.0, "standard"))
                    if q_mc > 0:
                        items.append(("Man Charge สำรวจภาคสนาม", q_mc, "Party-วัน", 990.0, factor, 0.0, "standard"))
                    if q_gc > 0:
                        items.append(("จัดทำหมุดควบคุม Ground Control", q_gc, "จุด", 5130.0, factor, 0.0, "standard"))
                    if items:
                        boq_details[("SVY", ro_no)] = items

        # DWG
        if "dwg" in wb.sheetnames:
            ws = wb["dwg"]
            for r in range(6, ws.max_row + 1):
                ro_no = extract_ro_int(ws.cell(r, 2).value)
                if ro_no is None:
                    continue
                val = float(ws.cell(r, 31).value or 0)
                cum_vals[("DWG", ro_no, pno)] = val
                if pno == 1 and ("DWG", ro_no) not in boq_details:
                    items = []
                    cols = [
                        (7, "เขียนแบบรายละเอียด/แผนที่ภูมิประเทศ", "แผ่น", 2640.0),
                        (9, "พิมพ์แบบกระดาษขาว A0", "แผ่น", 880.0),
                        (11, "พิมพ์แบบกระดาษขาว A1", "แผ่น", 520.0),
                        (13, "พิมพ์แบบกระดาษขาว A2", "แผ่น", 290.0),
                        (15, "พิมพ์แบบกระดาษขาว A3", "แผ่น", 110.0),
                        (17, "พิมพ์แบบกระดาษขาว A4", "แผ่น", 60.0),
                        (21, "พิมพ์แบบกระดาษไข A1", "แผ่น", 1030.0),
                        (23, "พิมพ์แบบกระดาษไข A2", "แผ่น", 520.0),
                        (25, "พิมพ์แบบกระดาษไข A3", "แผ่น", 170.0),
                        (27, "ปูระวาง", "ระวาง", 3370.0),
                        (29, "Man Charge ด้านเขียนแบบ", "คน-วัน", 6740.0),
                    ]
                    for c_idx, nm, unit, rate in cols:
                        q = float(ws.cell(r, c_idx).value or 0)
                        if q > 0:
                            items.append((nm, q, unit, rate, 1.0, 0.0, "standard"))
                    if items:
                        boq_details[("DWG", ro_no)] = items

        # MMP
        if "mmp" in wb.sheetnames:
            ws = wb["mmp"]
            for r in range(6, ws.max_row + 1):
                ro_no = extract_ro_int(ws.cell(r, 2).value)
                if ro_no is None:
                    continue
                val = float(ws.cell(r, 37).value or 0)
                cum_vals[("MMP", ro_no, pno)] = val
                if pno == 1 and ("MMP", ro_no) not in boq_details:
                    items = []
                    cols = [
                        (7, "จัดทำแผนที่/ภาพถ่าย/Retouch/Perspective", "แผ่น", 2635.91),
                        (9, "พิมพ์กระดาษขาว A0", "แผ่น", 880.0),
                        (11, "พิมพ์กระดาษขาว A1", "แผ่น", 520.0),
                        (13, "พิมพ์กระดาษขาว A2", "แผ่น", 290.0),
                        (15, "พิมพ์กระดาษขาว A3", "แผ่น", 110.0),
                        (17, "พิมพ์กระดาษขาว A4", "แผ่น", 60.0),
                        (21, "พิมพ์กระดาษไข A1", "แผ่น", 1030.0),
                        (23, "พิมพ์กระดาษไข A2", "แผ่น", 520.0),
                        (27, "ถ่ายเอกสาร A3", "แผ่น", 9.32),
                        (29, "ถ่ายเอกสาร A4", "แผ่น", 6.0),
                        (31, "สแกนเอกสาร A4", "หน้า", 60.0),
                        (33, "ปูระวาง", "ระวาง", 3370.0),
                        (35, "Man Charge ด้านการจัดการ/โปรแกรม/นำเสนอ", "คน-วัน", 6740.0),
                    ]
                    for c_idx, nm, unit, rate in cols:
                        q = float(ws.cell(r, c_idx).value or 0)
                        if q > 0:
                            items.append((nm, q, unit, rate, 1.0, 0.0, "standard"))
                    if items:
                        boq_details[("MMP", ro_no)] = items

    return cum_vals, boq_details


def seed_all(reset=True):
    if reset and os.path.exists(os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "numap.db")):
        os.remove(os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "numap.db"))

    init_db()
    conn = get_conn()
    cur = conn.cursor()
    seed_default_unit_rates(conn)

    # 1. Import Contacts from IH-28.xlsx (sheet รายชื่อ)
    if os.path.exists(IH28_EXCEL):
        wb_c = openpyxl.load_workbook(IH28_EXCEL, data_only=True)
        ws_c = wb_c["รายชื่อ"]
        contacts_to_insert = []
        for r in range(4, ws_c.max_row + 1):
            disp = ws_c.cell(r, 6).value
            if not disp:
                continue
            prefix = str(ws_c.cell(r, 2).value or "").strip()
            first = str(ws_c.cell(r, 3).value or "").strip()
            last = str(ws_c.cell(r, 4).value or "").strip()
            ag = normalize_agency(ws_c.cell(r, 7).value or "")
            sub = str(ws_c.cell(r, 8).value or "").strip()
            pos = str(ws_c.cell(r, 9).value or "").strip()
            contacts_to_insert.append((
                prefix, first, last, str(disp).strip(),
                ag, get_agency_full_name(ag), sub, pos
            ))
        cur.executemany("""
            INSERT INTO contacts (prefix, first_name, last_name, display_name, agency_code, agency_full_name, sub_agency, position)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, contacts_to_insert)

    # 2. Create Project IH-27 (Historical 11 periods, Active by default for instant demo & validation)
    cur.execute("""
        INSERT INTO projects (code, name, contract_value, monthly_billing, monthly_target, total_periods, is_active)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        "IH-27",
        "โครงการจ้างที่ปรึกษาเพื่อสำรวจ ออกแบบ ศึกษารายละเอียดเบื้องต้น ประเมินราคาฯ (NUMAP 27 - ข้อมูลจริง 11 งวด)",
        25698029.50, 2336184.50, 2803421.40, 11, 1
    ))
    ih27_id = cur.lastrowid

    ih27_periods_def = [
        (1, "พ.ย. 68", "1 พ.ย. 68 - 30 พ.ย. 68", "2025-11-01", "2025-11-30"),
        (2, "ธ.ค. 68", "1 ธ.ค. 68 - 31 ธ.ค. 68", "2025-12-01", "2025-12-31"),
        (3, "ม.ค. 69", "1 ม.ค. 69 - 31 ม.ค. 69", "2026-01-01", "2026-01-31"),
        (4, "ก.พ. 69", "1 ก.พ. 69 - 28 ก.พ. 69", "2026-02-01", "2026-02-28"),
        (5, "มี.ค. 69", "1 มี.ค. 69 - 31 มี.ค. 69", "2026-03-01", "2026-03-31"),
        (6, "เม.ย. 69", "1 เม.ย. 69 - 30 เม.ย. 69", "2026-04-01", "2026-04-30"),
        (7, "พ.ค. 69", "1 พ.ค. 69 - 31 พ.ค. 69", "2026-05-01", "2026-05-31"),
        (8, "มิ.ย. 69", "1 มิ.ย. 69 - 30 มิ.ย. 69", "2026-06-01", "2026-06-30"),
        (9, "ก.ค. 69", "1 ก.ค. 69 - 31 ก.ค. 69", "2026-07-01", "2026-07-31"),
        (10, "ส.ค. 69", "1 ส.ค. 69 - 31 ส.ค. 69", "2026-08-01", "2026-08-31"),
        (11, "ก.ย. 69", "1 ก.ย. 69 - 30 ก.ย. 69", "2026-09-01", "2026-09-30"),
    ]
    ih27_period_ids = {}
    for pno, mlbl, dr, sd, ed in ih27_periods_def:
        cur.execute("""
            INSERT INTO periods (project_id, period_no, month_label, date_range_text, start_date, end_date, contract_amount, target_amount, status)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (ih27_id, pno, mlbl, dr, sd, ed, 2336184.50, 2803421.40, "draft"))
        ih27_period_ids[pno] = cur.lastrowid

    # Load Unit Rates map for FK lookup
    ur_rows = cur.execute("SELECT * FROM unit_rates").fetchall()
    ur_by_name = {(r["work_group"], r["item_name"]): r["id"] for r in ur_rows}

    # Load Contacts sub_agency map
    c_rows = cur.execute("SELECT * FROM contacts").fetchall()
    c_map = {c["display_name"]: dict(c) for c in c_rows}

    # Import IH-27 ROs & Period Claims + Valuations
    cum_vals, boq_details = load_valuation_history()

    if os.path.exists(IH27_RO_EXCEL):
        wb_ro = openpyxl.load_workbook(IH27_RO_EXCEL, data_only=True)
        ws_ro = wb_ro["รวมงาน"]

        # Note: in สรุปมูลค่างาน_IH_27-1.xlsx, RO numbering in MMP/DWG had shifted IDs vs Master RO Sheet (e.g. DWG 11,14,15; MMP 9,11 -> RO 10,13 in Master sheet!)
        # Explicit mapping for Period 1 ROs where valuation sheet RO differed slightly from master sheet
        p1_val_alias = {
            ("MMP", 10): ("MMP", 9),
            ("MMP", 13): ("MMP", 11),
        }

        for r in range(4, ws_ro.max_row + 1):
            ro_id = ws_ro.cell(r, 3).value
            if ro_id is None:
                continue
            ro_no = int(ro_id)
            wg = str(ws_ro.cell(r, 2).value or "MMP").strip().upper()
            desc = str(ws_ro.cell(r, 4).value or "").strip()
            req_date = to_iso_date(ws_ro.cell(r, 5).value)
            contact_name = str(ws_ro.cell(r, 6).value or "").strip()
            agency = normalize_agency(ws_ro.cell(r, 7).value or "")
            total_pct_val = float(ws_ro.cell(r, 8).value or 0)
            assign_to = str(ws_ro.cell(r, 9).value or "").strip()
            comp_date = to_iso_date(ws_ro.cell(r, 10).value)

            # Per-period percentages (cols 11..21 -> Period 1..11)
            period_pcts = {}
            first_period = None
            for pno in range(1, 12):
                v = ws_ro.cell(r, 10 + pno).value
                if v is not None and first_period is None:
                    first_period = pno
                pv = float(v) * 100.0 if v is not None else 0.0
                if pv > 0:
                    period_pcts[pno] = round(pv, 2)

            if req_date:
                try:
                    dt = datetime.strptime(req_date, "%Y-%m-%d")
                    req_pno = (dt.year - 2025) * 12 + (dt.month - 11) + 1
                    if 1 <= req_pno <= 11:
                        first_period = req_pno if first_period is None else min(first_period, req_pno)
                except Exception:
                    pass
            if first_period is None:
                first_period = 1

            title, proj_name = parse_title_and_project(desc, wg)
            sub_agency = c_map.get(contact_name, {}).get("sub_agency", "")

            # Determine Period 1 valuation & cumulative max valuation from Excel valuation sheets
            lookup_key = p1_val_alias.get((wg, ro_no), (wg, ro_no))
            boq_list = boq_details.get(lookup_key, [])

            # Find historical valuation deltas across periods 1..11
            hist_vals = {}
            prev_c = 0.0
            for pn in range(1, 12):
                k = (lookup_key[0], lookup_key[1], pn) if pn == 1 else (wg, ro_no, pn)
                if k in cum_vals:
                    cv = cum_vals[k]
                    diff = max(0.0, round(cv - prev_c, 2))
                    if diff > 0:
                        hist_vals[pn] = diff
                    prev_c = max(prev_c, cv)

            # Compute estimated_value (full 100% value)
            est_val = 0.0
            if boq_list:
                # Special case: Period 1 RO 16 SVY had 15% in Master sheet & 201,082.50 in Valuation sheet P1 -> full estimate scaled or latest cum_val
                boq_sum = sum(calculate_boq_item_total(q, up, fac, bf, ct) for (_, q, _, up, fac, bf, ct) in boq_list)
                est_val = round(boq_sum, 2)
                if ro_no == 16 and wg == "SVY":
                    # Period 1 claimed 15%, valued at 201,082.50 -> full 100% value = 201082.50 / 0.15 = 1,340,550
                    est_val = round(boq_sum / 0.15, 2)
                    boq_list = [("สำรวจพื้นที่ภูมิประเทศ (คิดแบบขั้นบันไดตามไร่) + Ground Control [มูลค่าเต็มโครงการ]", 1.0, "โครงการ", est_val, 1.0, 0.0, "standard")]
            elif hist_vals:
                total_claimed_sum = sum(hist_vals.values())
                pct_sum = sum(period_pcts.values())
                est_val = round(total_claimed_sum / (pct_sum / 100.0), 2) if pct_sum > 0 else round(total_claimed_sum, 2)
            elif first_period == 1 and ro_no in (12, 17):
                # RO 12 wasn't billed in IH_27-1, RO 17 was billed later (DWG)
                est_val = 0.0 if ro_no == 12 else 15000.0
            else:
                # Default base estimate by work group so every RO can be simulated nicely
                est_val = {"DSN": 250000.0, "SVY": 120000.0, "DWG": 15000.0, "MMP": 25000.0}.get(wg, 30000.0)

            actual_pct = min(100.0, round(total_pct_val * 100.0, 2))
            result_txt = (
                f"ดำเนินการแล้วเสร็จ ({actual_pct:.0f}%)"
                if actual_pct >= 99.99
                else f"อยู่ระหว่างดำเนินการ (แล้วเสร็จ {actual_pct:.0f}%)"
            )

            cur.execute("""
                INSERT INTO work_orders (
                    project_id, ro_number, work_group, title, project_name, description,
                    request_date, contact_name, agency_code, sub_agency, assign_to,
                    complete_date, actual_pct, estimated_value, result_summary, created_period_no
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                ih27_id, ro_no, wg, title, proj_name, desc,
                req_date, contact_name, agency, sub_agency, assign_to,
                comp_date, actual_pct, est_val, result_txt, first_period
            ))
            wo_id = cur.lastrowid

            # Insert BOQ items
            if boq_list:
                for nm, qty, unit, up, fac, bf, ct in boq_list:
                    tot = calculate_boq_item_total(qty, up, fac, bf, ct)
                    ur_id = ur_by_name.get((wg, nm))
                    cur.execute("""
                        INSERT INTO ro_boq_items (work_order_id, unit_rate_id, item_name, quantity, unit, unit_price, inhouse_factor, base_fee, calc_type, total_amount)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (wo_id, ur_id, nm, qty, unit, up, fac, bf, ct, tot))
            else:
                cur.execute("""
                    INSERT INTO ro_boq_items (work_order_id, unit_rate_id, item_name, quantity, unit, unit_price, inhouse_factor, base_fee, calc_type, total_amount)
                    VALUES (?, NULL, ?, 1, 'งาน', ?, 1.0, 0.0, 'standard', ?)
                """, (wo_id, f"ประมาณการมูลค่างาน {wg}", est_val, est_val))

            # Insert period claims
            for pno, cpct in period_pcts.items():
                if pno == 1 and 1 in hist_vals:
                    cval = hist_vals[1]
                elif pno in hist_vals:
                    cval = hist_vals[pno]
                else:
                    cval = round(est_val * (cpct / 100.0), 2)
                cur.execute("""
                    INSERT INTO period_claims (period_id, work_order_id, claimed_pct, claimed_value, is_deferred, note)
                    VALUES (?, ?, ?, ?, 0, '')
                """, (ih27_period_ids[pno], wo_id, cpct, cval))

            # Ensure Period 1 RO 17 (0%) is explicitly visible in Period 1 claims with 0% so it shows as active backlog
            if first_period == 1 and 1 not in period_pcts:
                cur.execute("""
                    INSERT INTO period_claims (period_id, work_order_id, claimed_pct, claimed_value, is_deferred, note)
                    VALUES (?, ?, 0.0, 0.0, 0, 'รอเขียนแบบหลังงานสำรวจ')
                """, (ih27_period_ids[1], wo_id))

    # 3. Create Project IH-28 (New project starting Nov 17, 2026 - Oct 16, 2027)
    cur.execute("""
        INSERT INTO projects (code, name, contract_value, monthly_billing, monthly_target, total_periods, is_active)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        "IH-28",
        "โครงการจ้างที่ปรึกษาเพื่อสำรวจ ออกแบบ ศึกษารายละเอียดเบื้องต้น ประเมินราคาฯ (NUMAP 28 - โครงการใหม่)",
        25764530.00, 2342230.00, 2810676.00, 11, 0
    ))
    ih28_id = cur.lastrowid

    ih28_periods_def = [
        (1, "พ.ย.-ธ.ค. 69", "17 พ.ย. 69 - 16 ธ.ค. 69", "2026-11-17", "2026-12-16", 2342230.00),
        (2, "ธ.ค. 69-ม.ค. 70", "17 ธ.ค. 69 - 16 ม.ค. 70", "2026-12-17", "2027-01-16", 2342230.00),
        (3, "ม.ค.-ก.พ. 70", "17 ม.ค. 70 - 16 ก.พ. 70", "2027-01-17", "2027-02-16", 2342230.00),
        (4, "ก.พ.-มี.ค. 70", "17 ก.พ. 70 - 16 มี.ค. 70", "2027-02-17", "2027-03-16", 2342230.00),
        (5, "มี.ค.-เม.ย. 70", "17 มี.ค. 70 - 16 เม.ย. 70", "2027-03-17", "2027-04-16", 2342230.00),
        (6, "เม.ย.-พ.ค. 70", "17 เม.ย. 70 - 16 พ.ค. 70", "2027-04-17", "2027-05-16", 2342230.00),
        (7, "พ.ค.-มิ.ย. 70", "17 พ.ค. 70 - 16 มิ.ย. 70", "2027-05-17", "2027-06-16", 2342230.00),
        (8, "มิ.ย.-ก.ค. 70", "17 มิ.ย. 70 - 16 ก.ค. 70", "2027-06-17", "2027-07-16", 2342230.00),
        (9, "ก.ค.-ส.ค. 70", "17 ก.ค. 70 - 16 ส.ค. 70", "2027-07-17", "2027-08-16", 2342230.00),
        (10, "ส.ค.-ก.ย. 70", "17 ส.ค. 70 - 16 ก.ย. 70", "2027-08-17", "2027-09-16", 2342230.00),
        (11, "ก.ย.-ต.ค. 70", "17 ก.ย. 70 - 16 ต.ค. 70", "2027-09-17", "2027-10-16", 2342230.00),
    ]
    for pno, mlbl, dr, sd, ed, bill_amt in ih28_periods_def:
        cur.execute("""
            INSERT INTO periods (project_id, period_no, month_label, date_range_text, start_date, end_date, contract_amount, target_amount, status)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (ih28_id, pno, mlbl, dr, sd, ed, bill_amt, round(bill_amt * 1.20, 2), "draft"))

    seed_default_committees(conn)
    conn.commit()
    conn.close()
    print("Seed completed successfully.")


if __name__ == "__main__":
    seed_all(reset=True)
