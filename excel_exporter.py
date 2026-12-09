import io
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from db import (
    GROUP_ORDER, GROUP_LABELS, GROUP_SHORT_LABELS, get_conn
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")

THIN_SIDE = Side(style="thin", color="BFBFBF")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
FONT_HEADER = Font(name="TH Sarabun New", size=14, bold=True, color="FFFFFF")
FONT_TITLE = Font(name="TH Sarabun New", size=16, bold=True, color="1E293B")
FONT_BOLD = Font(name="TH Sarabun New", size=14, bold=True, color="0F172A")
FONT_BODY = Font(name="TH Sarabun New", size=14, color="1E293B")

FILL_NAVY = PatternFill("solid", fgColor="1E3A8A")
FILL_SLATE = PatternFill("solid", fgColor="334155")
FILL_SUB = PatternFill("solid", fgColor="E2E8F0")
FILL_ALT = PatternFill("solid", fgColor="F8FAFC")


def _style_header_row(ws, row_idx, max_col, fill=FILL_NAVY):
    for c in range(1, max_col + 1):
        cell = ws.cell(row_idx, c)
        cell.font = FONT_HEADER
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_ALL


def _style_data_cell(cell, align="left", bold=False, num_format=None, fill=None):
    cell.font = FONT_BOLD if bold else FONT_BODY
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = BORDER_ALL
    if num_format:
        cell.number_format = num_format
    if fill:
        cell.fill = fill


def _wb_to_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generate_summary_report_excel(ctx):
    """สรุปตาราง Report No <code-pno>.xlsx: ตาราง 2.1, 2.2, 3.1, 3.3 + ชีต งานใหม่ / งานค้าง"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "สรุป"

    pno = ctx["period"]["period_no"]
    proj = ctx["project"]
    t21 = ctx["table_2_1"]
    t22 = ctx["table_2_2"]

    ws["A1"] = f"สรุปตารางรายงานประจำเดือน {proj['code']} งวดที่ {pno} ({ctx['date_range_short']})"
    ws["A1"].font = FONT_TITLE

    # Table 2.1
    ws["A3"] = "ตาราง 2.1 แสดงปริมาณงานที่ได้รับมอบหมายแยกตามหน่วยงานและกลุ่มงาน"
    ws["A3"].font = FONT_BOLD
    headers_21 = ["หน่วยงาน", "ออกแบบ", "สำรวจ", "เขียนแบบ", "จัดการ", "รวม"]
    for c, h in enumerate(headers_21, start=1):
        ws.cell(4, c, h)
    _style_header_row(ws, 4, 6)

    r_idx = 5
    for r in t21["rows"]:
        vals = [r["agency_code"], r["counts"]["DSN"], r["counts"]["SVY"], r["counts"]["DWG"], r["counts"]["MMP"], r["total"]]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(r_idx, c, v)
            _style_data_cell(cell, align="center" if c > 1 else "left", num_format="#,##0" if c > 1 else None)
        r_idx += 1

    # Sum row & Pct row
    sum_row_idx = r_idx
    ws.cell(sum_row_idx, 1, "รวม")
    for idx_g, g in enumerate(GROUP_ORDER):
        col_let = openpyxl.utils.get_column_letter(2 + idx_g)
        ws.cell(sum_row_idx, 2 + idx_g, f"=SUM({col_let}5:{col_let}{sum_row_idx-1})" if sum_row_idx > 5 else 0)
    ws.cell(sum_row_idx, 6, f"=SUM(B{sum_row_idx}:E{sum_row_idx})")
    for c in range(1, 7):
        _style_data_cell(ws.cell(sum_row_idx, c), align="center" if c > 1 else "left", bold=True, num_format="#,##0" if c > 1 else None, fill=FILL_SUB)

    pct_row_idx = sum_row_idx + 1
    ws.cell(pct_row_idx, 1, "คิดเป็นร้อยละ")
    for c in range(2, 7):
        col_let = openpyxl.utils.get_column_letter(c)
        ws.cell(pct_row_idx, c, f"=IFERROR(ROUND({col_let}{sum_row_idx}/$F${sum_row_idx}*100,2),0)")
    for c in range(1, 7):
        _style_data_cell(ws.cell(pct_row_idx, c), align="center" if c > 1 else "left", bold=True, num_format="0.00" if c > 1 else None, fill=FILL_ALT)

    # Table 2.2
    t22_start = pct_row_idx + 2
    ws.cell(t22_start, 1, "ตาราง 2.2 เปรียบเทียบงานระหว่างดำเนินการและงานแล้วเสร็จ").font = FONT_BOLD
    h22 = ["กลุ่มงาน", "ทั้งหมด (จำนวน)", "ทั้งหมด (ร้อยละ)", "ระหว่างดำเนินการ (จำนวน)", "ระหว่างดำเนินการ (ร้อยละ)", "แล้วเสร็จ (จำนวน)", "แล้วเสร็จ (ร้อยละ)"]
    for c, h in enumerate(h22, start=1):
        ws.cell(t22_start + 1, c, h)
    _style_header_row(ws, t22_start + 1, 7)

    r_idx = t22_start + 2
    for row_info in t22["rows"]:
        vals = [
            row_info["label"], row_info["total"], row_info["total_pct"],
            row_info["in_progress"], row_info["in_progress_pct"],
            row_info["done"], row_info["done_pct"]
        ]
        for c, v in enumerate(vals, start=1):
            _style_data_cell(ws.cell(r_idx, c, v), align="left" if c == 1 else "center", num_format="0.00" if c in (3, 5, 7) else ("#,##0" if c > 1 else None))
        r_idx += 1

    gt22 = t22["grand_total"]
    inp_pct = round((t22["total_in_progress"] / gt22 * 100.0), 2) if gt22 > 0 else 0.0
    dn_pct = round((t22["total_done"] / gt22 * 100.0), 2) if gt22 > 0 else 0.0
    tot22_vals = ["รวม", gt22, 100.0 if gt22 > 0 else 0.0, t22["total_in_progress"], inp_pct, t22["total_done"], dn_pct]
    for c, v in enumerate(tot22_vals, start=1):
        _style_data_cell(ws.cell(r_idx, c, v), align="left" if c == 1 else "center", bold=True, num_format="0.00" if c in (3, 5, 7) else ("#,##0" if c > 1 else None), fill=FILL_SUB)

    # Table 3.3 Count per month across periods 1..11
    t33_start = r_idx + 2
    ws.cell(t33_start, 1, "ตาราง 3.3 สรุปปริมาณใบสั่งงานแต่ละเดือน").font = FONT_BOLD
    total_p = proj["total_periods"]
    ws.cell(t33_start + 1, 1, "กลุ่มงาน")
    for pn in range(1, total_p + 1):
        ws.cell(t33_start + 1, 1 + pn, f"ครั้งที่ {pn}")
    ws.cell(t33_start + 1, 2 + total_p, "รวมสะสม")
    _style_header_row(ws, t33_start + 1, 2 + total_p)

    # Query counts across periods
    conn = get_conn()
    all_wos = conn.execute("SELECT work_group, created_period_no FROM work_orders WHERE project_id = ?", (proj["id"],)).fetchall()
    conn.close()

    for idx_g, g in enumerate(GROUP_ORDER):
        rr = t33_start + 2 + idx_g
        _style_data_cell(ws.cell(rr, 1, GROUP_SHORT_LABELS[g]), align="left")
        row_sum = 0
        for pn in range(1, total_p + 1):
            cnt = sum(1 for w in all_wos if w["work_group"].upper() == g and w["created_period_no"] == pn) if pn <= pno else 0
            row_sum += cnt
            _style_data_cell(ws.cell(rr, 1 + pn, cnt), align="center", num_format="#,##0")
        _style_data_cell(ws.cell(rr, 2 + total_p, row_sum), align="center", bold=True, num_format="#,##0")

    for col in ws.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = 16
    ws.column_dimensions["A"].width = 28

    # Additional Sheets: งานใหม่ & งานค้าง
    for title_s, items in [("งานใหม่", ctx["new_ros"]), ("งานค้าง", ctx["unfinished_end"])]:
        ws_s = wb.create_sheet(title_s)
        headers = ["No.", "RO", "ID", "รายละเอียด", "Request Date", "โดย", "หน่วยงาน", "Percent สะสม (%)", "Assign to", "Complete Date"]
        for c, h in enumerate(headers, start=1):
            ws_s.cell(1, c, h)
        _style_header_row(ws_s, 1, len(headers))
        for idx, it in enumerate(items, start=1):
            vals = [idx, it["work_group"], it["ro_number"], it["description"], it["request_date_thai"], it["contact_name"], it["agency_code"], it["cum_claimed_pct"], it["assign_to"], it["complete_date_thai"]]
            for c, v in enumerate(vals, start=1):
                _style_data_cell(ws_s.cell(1 + idx, c, v), align="center" if c in (1, 2, 3, 5, 7, 8, 10) else "left")
        ws_s.column_dimensions["D"].width = 48
        ws_s.column_dimensions["F"].width = 24

    # Sheet: คณะกรรมการตรวจรับ
    ws_cm = wb.create_sheet("คณะกรรมการตรวจรับ")
    ws_cm["A1"] = f"รายชื่อคณะกรรมการตรวจรับพัสดุในงานจ้างที่ปรึกษา — {proj['code']} งวดที่ {pno} ({ctx['date_range_short']})"
    ws_cm["A1"].font = FONT_TITLE

    committee = ctx.get("committee")
    if committee:
        meta_rows = [
            ("โครงการ", proj["name"]),
            ("คำสั่งแต่งตั้ง", committee.get("order_no") or "-"),
            ("สั่ง ณ วันที่", committee.get("order_date_thai") or "-"),
            ("เรื่อง", committee.get("order_subject") or "-"),
            ("มีผลตั้งแต่งวดที่", f"งวดที่ {committee.get('effective_from_period', 1)}"),
        ]
        for idx_m, (k_lbl, v_val) in enumerate(meta_rows, start=3):
            _style_data_cell(ws_cm.cell(idx_m, 1, k_lbl), align="left", bold=True, fill=FILL_ALT)
            ws_cm.merge_cells(start_row=idx_m, start_column=1, end_row=idx_m, end_column=2)
            _style_data_cell(ws_cm.cell(idx_m, 2, None), align="left", bold=True, fill=FILL_ALT)
            _style_data_cell(ws_cm.cell(idx_m, 3, v_val), align="left")
            ws_cm.merge_cells(start_row=idx_m, start_column=3, end_row=idx_m, end_column=7)
            for col_m in range(4, 8):
                _style_data_cell(ws_cm.cell(idx_m, col_m, None), align="left")

        hdr_row = 9
        cm_headers = ["ลำดับ", "คำนำหน้า", "ชื่อ - สกุล", "ตำแหน่ง", "สังกัด", "ตำแหน่งในคณะกรรมการ", "หมายเหตุ"]
        for c, h in enumerate(cm_headers, start=1):
            ws_cm.cell(hdr_row, c, h)
        _style_header_row(ws_cm, hdr_row, len(cm_headers))

        members = committee.get("members") or []
        for idx, m in enumerate(members, start=1):
            rr = hdr_row + idx
            is_chair = "ประธาน" in (m.get("role") or "")
            vals = [
                idx,
                m.get("prefix") or "",
                m.get("full_name") or "",
                m.get("position_text") or "-",
                m.get("agency_text") or "-",
                m.get("role") or "กรรมการ",
                m.get("note") or "",
            ]
            for c, v in enumerate(vals, start=1):
                _style_data_cell(
                    ws_cm.cell(rr, c, v),
                    align="center" if c in (1, 6) else "left",
                    bold=is_chair and c in (3, 6),
                    fill=FILL_ALT if idx % 2 == 0 else None,
                )

        foot_r = hdr_row + len(members) + 2
        if committee.get("duties"):
            _style_data_cell(ws_cm.cell(foot_r, 1, "อำนาจและหน้าที่"), align="left", bold=True, fill=FILL_SUB)
            ws_cm.merge_cells(start_row=foot_r, start_column=1, end_row=foot_r, end_column=2)
            _style_data_cell(ws_cm.cell(foot_r, 2, None), align="left", bold=True, fill=FILL_SUB)
            _style_data_cell(ws_cm.cell(foot_r, 3, committee["duties"]), align="left")
            ws_cm.merge_cells(start_row=foot_r, start_column=3, end_row=foot_r, end_column=7)
            for col_m in range(4, 8):
                _style_data_cell(ws_cm.cell(foot_r, col_m, None), align="left")
            foot_r += 1
        if committee.get("signer_name") or committee.get("signer_position"):
            signer_txt = " — ".join(x for x in [committee.get("signer_name"), committee.get("signer_position")] if x)
            _style_data_cell(ws_cm.cell(foot_r, 1, "ผู้ลงนามคำสั่ง"), align="left", bold=True, fill=FILL_SUB)
            ws_cm.merge_cells(start_row=foot_r, start_column=1, end_row=foot_r, end_column=2)
            _style_data_cell(ws_cm.cell(foot_r, 2, None), align="left", bold=True, fill=FILL_SUB)
            _style_data_cell(ws_cm.cell(foot_r, 3, signer_txt), align="left")
            ws_cm.merge_cells(start_row=foot_r, start_column=3, end_row=foot_r, end_column=7)
            for col_m in range(4, 8):
                _style_data_cell(ws_cm.cell(foot_r, col_m, None), align="left")
    else:
        ws_cm["A3"] = f"ยังไม่ได้ระบุรายชื่อคณะกรรมการตรวจรับสำหรับโครงการ {proj['code']} งวดที่ {pno}"
        ws_cm["A3"].font = FONT_BODY

    for col_let, w in [("A", 8), ("B", 14), ("C", 28), ("D", 38), ("E", 34), ("F", 24), ("G", 24)]:
        ws_cm.column_dimensions[col_let].width = w

    return _wb_to_bytes(wb)


def generate_ro_master_excel(ctx):
    """รายการใบสั่งงาน_<code-pno>.xlsx: Synced directly with Simulator claims!"""
    wb = openpyxl.Workbook()
    proj = ctx["project"]
    pno = ctx["period"]["period_no"]
    total_p = proj["total_periods"]

    # Sheet 1: งานใหม่
    # Sheet 2: งานค้าง (งานที่ยังไม่เสร็จ ณ สิ้นงวดนี้)
    # Sheet 3: รวมงาน (ทุก RO ตั้งแต่ต้นจนถึงงวดนี้ พร้อมคอลัมน์งวดที่ 1..11)
    conn = get_conn()
    all_wos = conn.execute(
        "SELECT * FROM work_orders WHERE project_id = ? AND created_period_no <= ? ORDER BY ro_number ASC",
        (proj["id"], pno)
    ).fetchall()
    claims = conn.execute("""
        SELECT pc.work_order_id, p.period_no, pc.claimed_pct
        FROM period_claims pc
        JOIN periods p ON p.id = pc.period_id
        WHERE p.project_id = ? AND p.period_no <= ?
    """, (proj["id"], pno)).fetchall()
    contacts = conn.execute("SELECT * FROM contacts ORDER BY id ASC").fetchall()
    conn.close()

    cmap = {(c["work_order_id"], c["period_no"]): float(c["claimed_pct"]) for c in claims}

    def _fill_ro_sheet(ws, sheet_title, rows_data):
        ws.title = sheet_title
        ws["A1"] = f"{sheet_title} — {proj['code']} งวดที่ {pno} ({ctx['date_range_short']})"
        ws["A1"].font = FONT_TITLE
        base_headers = ["No.", "RO", "ID", "รายละเอียด", "Request Date", "โดย", "หน่วยงาน", "Percent (%)", "Assign to", "Completed"]
        period_headers = [f"งวดที่ {pn}" for pn in range(1, total_p + 1)]
        headers = base_headers + period_headers
        for c, h in enumerate(headers, start=1):
            ws.cell(3, c, h)
        _style_header_row(ws, 3, len(headers))

        for idx, wo in enumerate(rows_data, start=1):
            r = 3 + idx
            wo_id = wo["id"]
            first_col_let = openpyxl.utils.get_column_letter(11)
            last_col_let = openpyxl.utils.get_column_letter(10 + total_p)
            pct_formula = f"=SUM({first_col_let}{r}:{last_col_let}{r})"
            cum_pct = sum(cmap.get((wo_id, pn), 0.0) for pn in range(1, pno + 1))
            comp_disp = wo["complete_date"] if cum_pct >= 99.999 else "-"
            vals = [idx, wo["work_group"], wo["ro_number"], wo["description"], wo["request_date"], wo["contact_name"], wo["agency_code"], pct_formula, wo["assign_to"], comp_disp]
            for c, v in enumerate(vals, start=1):
                _style_data_cell(ws.cell(r, c, v), align="center" if c in (1, 2, 3, 5, 7, 8, 10) else "left", num_format="0.0\"%\"" if c == 8 else None)
            for pn in range(1, total_p + 1):
                pv = cmap.get((wo_id, pn))
                _style_data_cell(ws.cell(r, 10 + pn, pv if pv is not None and pv > 0 else (0 if pn == wo["created_period_no"] else None)), align="center", num_format="0.0")

        ws.column_dimensions["D"].width = 48
        ws.column_dimensions["F"].width = 22
        ws.column_dimensions["E"].width = 13
        ws.column_dimensions["J"].width = 13

    ws_new = wb.active
    new_wos = [w for w in all_wos if w["created_period_no"] == pno]
    _fill_ro_sheet(ws_new, "งานใหม่", new_wos)

    ws_backlog = wb.create_sheet()
    unfinished_ids = {x["work_order_id"] for x in ctx["unfinished_end"]}
    backlog_wos = [w for w in all_wos if w["id"] in unfinished_ids]
    _fill_ro_sheet(ws_backlog, "งานค้าง", backlog_wos)

    ws_all = wb.create_sheet()
    _fill_ro_sheet(ws_all, "รวมงาน", all_wos)

    # Sheet: รายชื่อ
    ws_c = wb.create_sheet("รายชื่อ")
    c_headers = ["ลำดับ", "คำนำหน้า", "ชื่อ", "นามสกุล", "รายชื่อ", "สังกัด", "สังกัดเต็ม", "สังกัดย่อย", "ตำแหน่งประจำตัว"]
    for c, h in enumerate(c_headers, start=1):
        ws_c.cell(1, c, h)
    _style_header_row(ws_c, 1, len(c_headers))
    for idx, ct in enumerate(contacts, start=1):
        vals = [idx, ct["prefix"], ct["first_name"], ct["last_name"], ct["display_name"], ct["agency_code"], ct["agency_full_name"], ct["sub_agency"], ct["position"]]
        for c, v in enumerate(vals, start=1):
            _style_data_cell(ws_c.cell(1 + idx, c, v), align="center" if c in (1, 6) else "left")
    ws_c.column_dimensions["E"].width = 26
    ws_c.column_dimensions["G"].width = 28
    ws_c.column_dimensions["H"].width = 36

    return _wb_to_bytes(wb)


def generate_valuation_excel(ctx):
    """สรุปมูลค่างาน_<code-pno>.xlsx: สรุปมูลค่าผลงาน + ตารางเทียบยอดเบิก 11 งวด + รายละเอียด 4 กลุ่มงาน"""
    wb = openpyxl.Workbook()
    proj = ctx["project"]
    pno = ctx["period"]["period_no"]
    t41 = ctx["table_4_1"]
    total_p = proj["total_periods"]

    # Sheet 1: สรุปมูลค่าผลงาน
    ws = wb.active
    ws.title = "สรุปมูลค่าผลงาน"
    ws["A1"] = f"สรุปมูลค่าผลงาน {proj['code']} — ครั้งที่ {pno} ({ctx['date_range_short']})"
    ws["A1"].font = FONT_TITLE

    headers = ["ลำดับที่", "กลุ่มงาน", "มูลค่างวดนี้ (บาท)", "สัดส่วนงวดนี้ (%)", "มูลค่าสะสมถึงงวดก่อน (บาท)", "มูลค่าสะสมรวม (บาท)", "สัดส่วนรวม (%)"]
    for c, h in enumerate(headers, start=1):
        ws.cell(3, c, h)
    _style_header_row(ws, 3, len(headers))

    for idx, r_info in enumerate(t41["rows"], start=1):
        rr = 3 + idx
        vals = [idx, r_info["label"], r_info["this_value"], r_info["this_pct"], r_info["prev_value"], r_info["cum_value"], r_info["cum_pct"]]
        for c, v in enumerate(vals, start=1):
            _style_data_cell(ws.cell(rr, c, v), align="center" if c == 1 else ("left" if c == 2 else "right"), num_format="#,##0.00" if c >= 3 else None)

    rr_sum = 8
    sum_vals = ["", "รวมทั้งหมด", "=SUM(C4:C7)", "=SUM(D4:D7)", "=SUM(E4:E7)", "=SUM(F4:F7)", "=SUM(G4:G7)"]
    for c, v in enumerate(sum_vals, start=1):
        _style_data_cell(ws.cell(rr_sum, c, v), align="left" if c == 2 else "right", bold=True, num_format="#,##0.00" if c >= 3 else None, fill=FILL_SUB)

    ws.cell(10, 2, "มูลค่าสัญญา (บาท)").font = FONT_BOLD
    c_val = ws.cell(10, 3, proj["contract_value"])
    _style_data_cell(c_val, align="right", bold=True, num_format="#,##0.00")

    ws.cell(11, 2, "ทำงานไปแล้วคิดเป็น (% ของสัญญา)").font = FONT_BOLD
    c_pct = ws.cell(11, 3, "=IFERROR(F8/C10*100,0)")
    _style_data_cell(c_pct, align="right", bold=True, num_format="0.00\"%\"")

    ws.column_dimensions["B"].width = 44
    for col_let in ["C", "D", "E", "F", "G"]:
        ws.column_dimensions[col_let].width = 22

    # Sheet 2: เปรียบเทียบมูลค่างานถึงปัจจุบัน
    ws_cmp = wb.create_sheet("เปรียบเทียบมูลค่างานถึงปัจจุบัน")
    ws_cmp["A1"] = f"ตารางเปรียบเทียบมูลค่างานรายเดือนเทียบกับยอดเบิกจ่ายและเป้าหมาย (+20%) — {proj['code']}"
    ws_cmp["A1"].font = FONT_TITLE

    cmp_headers = ["ลำดับที่", "รายการ"] + [f"เดือนที่ {pn}" for pn in range(1, total_p + 1)] + ["รวมสะสม"]
    for c, h in enumerate(cmp_headers, start=1):
        ws_cmp.cell(3, c, h)
    _style_header_row(ws_cmp, 3, len(cmp_headers))

    rows_cmp_labels = [
        (1, "จำนวนเงินที่เบิกในแต่ละเดือน (บาท)"),
        (2, "มูลค่างานเฉลี่ยต่อเดือนที่ควรทำได้ (+20%)"),
        (3, "มูลค่างานที่ทำได้ต่อเดือน (บาท)"),
        (4, "ทำได้ มากกว่า / น้อยกว่า เงินที่เบิก (บาท)"),
        (5, "ทำได้ มากกว่า / น้อยกว่า เงินที่เบิก สะสม (บาท)"),
        (6, "ทำได้ มากกว่า / น้อยกว่า เป้าหมาย +20% (บาท)"),
    ]
    ps_map = {p["period_no"]: p for p in ctx["period_summaries"]}
    cum_diff_bill = 0.0
    for idx_r, (num, lbl) in enumerate(rows_cmp_labels):
        rr = 4 + idx_r
        _style_data_cell(ws_cmp.cell(rr, 1, num), align="center")
        _style_data_cell(ws_cmp.cell(rr, 2, lbl), align="left", bold=(num in (3, 5)))

    sum_col = 3 + total_p
    for pn in range(1, total_p + 1):
        col = 2 + pn
        p_info = ps_map.get(pn, {})
        bill = float(p_info.get("contract_amount", proj["monthly_billing"]))
        targ = float(p_info.get("target_amount", proj["monthly_target"]))
        ach = float(p_info.get("achieved_value", 0.0)) if pn <= pno else 0.0
        diff_b = ach - bill if pn <= pno else 0.0
        diff_t = ach - targ if pn <= pno else 0.0
        cum_diff_bill = (cum_diff_bill + diff_b) if pn <= pno else cum_diff_bill

        _style_data_cell(ws_cmp.cell(4, col, bill), align="right", num_format="#,##0.00")
        _style_data_cell(ws_cmp.cell(5, col, targ), align="right", num_format="#,##0.00")
        _style_data_cell(ws_cmp.cell(6, col, ach if pn <= pno else None), align="right", bold=True, num_format="#,##0.00")
        _style_data_cell(ws_cmp.cell(7, col, diff_b if pn <= pno else None), align="right", num_format="#,##0.00")
        _style_data_cell(ws_cmp.cell(8, col, cum_diff_bill if pn <= pno else None), align="right", bold=True, num_format="#,##0.00")
        _style_data_cell(ws_cmp.cell(9, col, diff_t if pn <= pno else None), align="right", num_format="#,##0.00")

    last_let = openpyxl.utils.get_column_letter(2 + total_p)
    for rr in range(4, 10):
        formula = f"=SUM(C{rr}:{last_let}{rr})" if rr != 8 else f"=INDEX(C8:{last_let}8,1,{pno})"
        _style_data_cell(ws_cmp.cell(rr, sum_col, formula), align="right", bold=True, num_format="#,##0.00", fill=FILL_SUB)

    ws_cmp.column_dimensions["B"].width = 46
    for c in range(3, sum_col + 1):
        ws_cmp.column_dimensions[openpyxl.utils.get_column_letter(c)].width = 16

    # Per-group detail sheets: dsn, svy, dwg, mmp
    for wg in GROUP_ORDER:
        ws_g = wb.create_sheet(wg.lower())
        ws_g["A1"] = f"สรุปผลงานเป็นมูลค่างาน {GROUP_LABELS[wg]} — งวดที่ {pno}"
        ws_g["A1"].font = FONT_TITLE
        items = [x for x in ctx["simulator_items"] if x["work_group"] == wg]
        if wg == "DSN":
            g_headers = [
                "ที่", "RO", "วันที่", "งานที่ได้รับมอบหมาย", "หน่วยงาน",
                "มูลค่างานออกแบบ 100% (บาท)", "ส่วนลดปรับยอด (บาท)", "รวมมูลค่างาน Inhouse 60% (บาท)",
                "% สะสมก่อนหน้า", "% เคลมงวดนี้", "มูลค่าเคลมงวดนี้ (บาท)", "% สะสมรวม", "สถานะ"
            ]
        else:
            g_headers = [
                "ที่", "RO", "วันที่", "งานที่ได้รับมอบหมาย", "หน่วยงาน",
                "มูลค่าเต็ม 100% (บาท)", "% สะสมก่อนหน้า", "% เคลมงวดนี้",
                "มูลค่าเคลมงวดนี้ (บาท)", "% สะสมรวม", "สถานะ"
            ]
        for c, h in enumerate(g_headers, start=1):
            ws_g.cell(3, c, h)
        _style_header_row(ws_g, 3, len(g_headers))

        for idx, it in enumerate(items, start=1):
            rr = 3 + idx
            st_lbl = "ทดไปงวดหน้า" if it["is_deferred"] else ("แล้วเสร็จ" if it["cum_claimed_pct"] >= 99.999 else "แบ่งเคลม/งานค้าง")
            if wg == "DSN":
                vals = [
                    idx, it["ro_number"], it["request_date_thai"], it["description"], it["agency_code"],
                    it.get("raw_estimated_value", it["estimated_value"]),
                    it.get("discount_amount", 0.0),
                    it["estimated_value"],
                    it["prev_claimed_pct"], it["claimed_pct"], it["claimed_value"], it["cum_claimed_pct"], st_lbl
                ]
                for c, v in enumerate(vals, start=1):
                    nf = "#,##0.00" if c in (6, 7, 8, 11) else ("0.00" if c in (9, 10, 12) else None)
                    al = "right" if c in (6, 7, 8, 9, 10, 11, 12) else ("center" if c in (1, 2, 3, 5, 13) else "left")
                    _style_data_cell(ws_g.cell(rr, c, v), align=al, num_format=nf)
            else:
                vals = [
                    idx, it["ro_number"], it["request_date_thai"], it["description"], it["agency_code"],
                    it["estimated_value"], it["prev_claimed_pct"], it["claimed_pct"],
                    it["claimed_value"], it["cum_claimed_pct"], st_lbl
                ]
                for c, v in enumerate(vals, start=1):
                    nf = "#,##0.00" if c in (6, 9) else ("0.00" if c in (7, 8, 10) else None)
                    al = "right" if c in (6, 7, 8, 9, 10) else ("center" if c in (1, 2, 3, 5, 11) else "left")
                    _style_data_cell(ws_g.cell(rr, c, v), align=al, num_format=nf)

        tot_r = 4 + len(items)
        _style_data_cell(ws_g.cell(tot_r, 4, f"รวมกลุ่มงาน {wg}"), align="right", bold=True, fill=FILL_SUB)
        if wg == "DSN":
            _style_data_cell(ws_g.cell(tot_r, 6, f"=SUM(F4:F{tot_r-1})" if items else 0), align="right", bold=True, num_format="#,##0.00", fill=FILL_SUB)
            _style_data_cell(ws_g.cell(tot_r, 7, f"=SUM(G4:G{tot_r-1})" if items else 0), align="right", bold=True, num_format="#,##0.00", fill=FILL_SUB)
            _style_data_cell(ws_g.cell(tot_r, 8, f"=SUM(H4:H{tot_r-1})" if items else 0), align="right", bold=True, num_format="#,##0.00", fill=FILL_SUB)
            _style_data_cell(ws_g.cell(tot_r, 11, f"=SUM(K4:K{tot_r-1})" if items else 0), align="right", bold=True, num_format="#,##0.00", fill=FILL_SUB)
            ws_g.column_dimensions["D"].width = 48
            for c_i in [6, 7, 8, 9, 10, 11, 12]:
                ws_g.column_dimensions[openpyxl.utils.get_column_letter(c_i)].width = 18
        else:
            _style_data_cell(ws_g.cell(tot_r, 9, f"=SUM(I4:I{tot_r-1})" if items else 0), align="right", bold=True, num_format="#,##0.00", fill=FILL_SUB)
            ws_g.column_dimensions["D"].width = 48
            for c_i in [6, 7, 8, 9, 10]:
                ws_g.column_dimensions[openpyxl.utils.get_column_letter(c_i)].width = 18

    return _wb_to_bytes(wb)


def _safe_set_cell(ws, r, c, value):
    cell = ws.cell(r, c)
    if not isinstance(cell, openpyxl.cell.cell.MergedCell):
        cell.value = value
        return True
    return False


def generate_schedule_excel(ctx):
    """แผนภูมิสรุปแผนงาน 3-<pno>.xlsx updated from Template."""
    tpath = os.path.join(TEMPLATE_DIR, "แผนภูมิสรุปแผนงาน 3-1.xlsx")
    wb = openpyxl.load_workbook(tpath)
    ws = wb.active
    unfinished = ctx["unfinished_end"]

    for r in range(6, 26):
        _safe_set_cell(ws, r, 1, None)
        _safe_set_cell(ws, r, 2, None)

    row_cursor = 6
    for idx, item in enumerate(unfinished, start=1):
        _safe_set_cell(ws, row_cursor, 1, idx)
        _safe_set_cell(ws, row_cursor, 2, item["description"])
        if row_cursor + 2 <= 35:
            _safe_set_cell(ws, row_cursor + 2, 2, f"(ใบสั่งงานเลขที่ {item['ro_code']} — แล้วเสร็จ {item['cum_claimed_pct']:.0f}%)")
        row_cursor += 4

    return _wb_to_bytes(wb)


def generate_all_excel_reports(ctx):
    pno = ctx["period"]["period_no"]
    code = ctx["project"]["code"]
    return {
        f"สรุปตาราง_Report_{code}-งวด{pno}.xlsx": generate_summary_report_excel(ctx),
        f"รายการใบสั่งงาน_{code}-งวด{pno}.xlsx": generate_ro_master_excel(ctx),
        f"สรุปมูลค่างาน_{code}-งวด{pno}.xlsx": generate_valuation_excel(ctx),
        f"แผนภูมิสรุปแผนงาน_3-{pno}_{code}.xlsx": generate_schedule_excel(ctx),
    }
