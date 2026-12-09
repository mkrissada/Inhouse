import copy
import io
import os
import re
import zipfile
import xml.etree.ElementTree as ET
import openpyxl

from db import (
    GROUP_ORDER, GROUP_LABELS, GROUP_SHORT_LABELS,
    format_thai_full_date, format_thai_short_date, THAI_MONTHS_SHORT
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

W = lambda tag: f"{{{NS_W}}}{tag}"
R = lambda tag: f"{{{NS_R}}}{tag}"
C = lambda tag: f"{{{NS_C}}}{tag}"
A = lambda tag: f"{{{NS_A}}}{tag}"


def _extract_ns_and_parse(xml_bytes):
    ns_map = {}
    for _, elem in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
        prefix, uri = elem
        ns_map[prefix] = uri
    for prefix, uri in ns_map.items():
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass
    root = ET.fromstring(xml_bytes)
    return root, ns_map


def _serialize_preserving_root_ns(root, original_bytes, ns_map):
    # Re-register namespaces right before tostring in case another parse registered conflicting default
    for prefix, uri in ns_map.items():
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass
    body_str = ET.tostring(root, encoding="unicode")
    orig_str = original_bytes.decode("utf-8", errors="ignore")
    # Preserve original xml declaration + root opening attributes (especially xmlns:* needed by mc:Ignorable)
    m_orig = re.search(r"<([A-Za-z0-9_:]+)\s+([^>]+?)>", orig_str, re.DOTALL)
    m_new = re.search(r"^<([A-Za-z0-9_:]+)(\s+[^>]*?)?(/?)>", body_str)
    if m_orig and m_new and not m_new.group(3):
        orig_attrs = m_orig.group(2)
        new_attrs = m_new.group(2) or ""
        # Collect xmlns:* missing in new_attrs
        missing_ns = []
        for ns_match in re.finditer(r'(xmlns(?::[A-Za-z0-9_-]+)?="[^"]*")', orig_attrs):
            decl = ns_match.group(1)
            key = decl.split("=")[0]
            if f"{key}=" not in new_attrs:
                missing_ns.append(decl)
        if missing_ns:
            injected = " " + " ".join(missing_ns)
            tag_name = m_new.group(1)
            body_str = f"<{tag_name}{new_attrs}{injected}>" + body_str[len(m_new.group(0)):]
    decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    return decl + body_str.encode("utf-8") if isinstance(body_str, bytes) else (decl + body_str).encode("utf-8")


def _direct_t_elems(p_el):
    """Collect <w:t> elements that belong directly to this <w:p>, without entering nested <w:p> (e.g. inside textboxes)."""
    result = []
    def walk(node):
        for child in node:
            if child.tag == W("p"):
                continue
            if child.tag == W("t"):
                result.append(child)
            else:
                walk(child)
    walk(p_el)
    return result


def _replace_text_in_paragraph(p_el, replacements):
    """Replace substrings in a <w:p> element even if split across <w:t> runs, keeping styling."""
    t_elems = _direct_t_elems(p_el)
    if not t_elems:
        return
    for old, new in replacements:
        if not old:
            continue
        search_from = 0
        for _ in range(20):
            full = "".join((t.text or "") for t in t_elems)
            idx = full.find(old, search_from)
            if idx < 0:
                break
            end_idx = idx + len(old)
            # Avoid matching "งวดที่ 1" when it's already "งวดที่ 11" (or "งวดที่ 10")
            if old.endswith("1") and end_idx < len(full) and full[end_idx].isdigit():
                search_from = end_idx
                continue
            pos = 0
            replaced_start = False
            for t in t_elems:
                txt = t.text or ""
                t_start = pos
                t_end = pos + len(txt)
                pos = t_end
                if t_end <= idx or t_start >= end_idx:
                    continue
                local_s = max(0, idx - t_start)
                local_e = min(len(txt), end_idx - t_start)
                if not replaced_start:
                    t.text = txt[:local_s] + new + txt[local_e:]
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    replaced_start = True
                else:
                    t.text = txt[:local_s] + txt[local_e:]
            search_from = idx + len(new)


def _set_paragraph_text(p_el, new_text):
    """Replace entire paragraph text while keeping <w:pPr> and first run's <w:rPr>."""
    first_r = p_el.find(f"./{W('r')}")
    rpr = None
    if first_r is not None:
        rpr_el = first_r.find(W("rPr"))
        if rpr_el is not None:
            rpr = copy.deepcopy(rpr_el)
    # Remove all runs and hyperlinks/etc except pPr
    for child in list(p_el):
        if child.tag != W("pPr"):
            p_el.remove(child)
    new_r = ET.SubElement(p_el, W("r"))
    if rpr is not None:
        new_r.append(rpr)
    new_t = ET.SubElement(new_r, W("t"))
    new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    new_t.text = str(new_text)


def _set_cell_text(tc_el, new_text):
    """Replace text inside a <w:tc> preserving first paragraph formatting and run style."""
    p_els = tc_el.findall(f"./{W('p')}")
    if not p_els:
        p_el = ET.SubElement(tc_el, W("p"))
    else:
        p_el = p_els[0]
        for extra_p in p_els[1:]:
            tc_el.remove(extra_p)
    lines = str(new_text).split("\n")
    _set_paragraph_text(p_el, lines[0])
    for extra_line in lines[1:]:
        new_p = copy.deepcopy(p_el)
        _set_paragraph_text(new_p, extra_line)
        tc_el.append(new_p)


def _build_global_text_replacements(ctx):
    period = ctx["period"]
    pno = period["period_no"]
    sd = period["start_date"]
    ed = period["end_date"]

    long_sd = format_thai_full_date(sd)
    long_ed = format_thai_full_date(ed)
    short_sd = format_thai_short_date(sd)
    short_ed = format_thai_short_date(ed)

    # Order longest/most specific patterns first
    return [
        ("ระหว่างวันที่ 1 พฤศจิกายน 2568 – วันที่ 30 พฤศจิกายน 2568", f"ระหว่างวันที่ {long_sd} – วันที่ {long_ed}"),
        ("ระหว่างวันที่ 1 พฤศจิกายน 2568 – 30 พฤศจิกายน 2568", f"ระหว่างวันที่ {long_sd} – {long_ed}"),
        ("ตั้งแต่วันที่ 1 พฤศจิกายน 2568 ถึง วันที่ 30 พฤศจิกายน 2568", f"ตั้งแต่วันที่ {long_sd} ถึง วันที่ {long_ed}"),
        ("1 พฤศจิกายน 2568 – 30 พฤศจิกายน 2568", f"{long_sd} – {long_ed}"),
        ("ระหว่างวันที่ 1 พ.ย. 68 ถึง 30 พ.ย. 68", f"ระหว่างวันที่ {short_sd} ถึง {short_ed}"),
        ("ถึงวันที่ 30 พฤศจิกายน 2568", f"ถึงวันที่ {long_ed}"),
        ("งวดที่ 1", f"งวดที่ {pno}"),
    ]


def _apply_replacements_all_xml_parts(out_zip_data, replacements):
    """Apply text replacements across document.xml and all header/footer XML parts."""
    for name in list(out_zip_data.keys()):
        if name == "word/document.xml" or re.match(r"word/(header|footer)\d+\.xml$", name):
            raw = out_zip_data[name]
            root, ns_map = _extract_ns_and_parse(raw)
            for p_el in root.findall(f".//{W('p')}"):
                _replace_text_in_paragraph(p_el, replacements)
            out_zip_data[name] = _serialize_preserving_root_ns(root, raw, ns_map)


def _read_zip_to_dict(template_name):
    tpath = os.path.join(TEMPLATE_DIR, template_name)
    data = {}
    with zipfile.ZipFile(tpath, "r") as zf:
        for item in zf.infolist():
            data[item.filename] = zf.read(item.filename)
    return data


def _dict_to_docx_bytes(zip_data):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fname, content in zip_data.items():
            zf.writestr(fname, content)
    return buf.getvalue()


def _update_chart_cache_series(chart_root, series_index, values, str_values=None):
    """Update <c:numCache> values (and optionally <c:strCache> categories) in chart.xml."""
    sers = chart_root.findall(f".//{C('ser')}")
    if series_index >= len(sers):
        return
    ser = sers[series_index]
    num_cache = ser.find(f".//{C('val')}//{C('numCache')}")
    if num_cache is not None:
        # Remove old pt elements
        for pt in list(num_cache.findall(C("pt"))):
            num_cache.remove(pt)
        pt_cnt = num_cache.find(C("ptCount"))
        if pt_cnt is None:
            pt_cnt = ET.SubElement(num_cache, C("ptCount"))
        non_none = [(idx, v) for idx, v in enumerate(values) if v is not None]
        pt_cnt.set("val", str(len(values)))
        for idx, val in non_none:
            pt = ET.SubElement(num_cache, C("pt"))
            pt.set("idx", str(idx))
            v_el = ET.SubElement(pt, C("v"))
            v_el.text = str(val)

    if str_values is not None:
        str_cache = ser.find(f".//{C('cat')}//{C('strCache')}")
        if str_cache is not None:
            for pt in list(str_cache.findall(C("pt"))):
                str_cache.remove(pt)
            pt_cnt = str_cache.find(C("ptCount"))
            if pt_cnt is None:
                pt_cnt = ET.SubElement(str_cache, C("ptCount"))
            pt_cnt.set("val", str(len(str_values)))
            for idx, sv in enumerate(str_values):
                pt = ET.SubElement(str_cache, C("pt"))
                pt.set("idx", str(idx))
                v_el = ET.SubElement(pt, C("v"))
                v_el.text = str(sv)


def generate_toc_docx(ctx):
    """Update สารบัญ.docx (period number & date range in cover/toc & headers)."""
    zdata = _read_zip_to_dict("สารบัญ.docx")
    _apply_replacements_all_xml_parts(zdata, _build_global_text_replacements(ctx))
    return _dict_to_docx_bytes(zdata)


def generate_ch2_tables_docx(ctx):
    """Update บทที่ 2- ตารางรายละเอียดงาน.docx (Tables 2.1, 2.2, 2.3.1 x 4 groups + Charts 1..3)."""
    zdata = _read_zip_to_dict("บทที่ 2- ตารางรายละเอียดงาน.docx")
    replacements = _build_global_text_replacements(ctx)

    raw_doc = zdata["word/document.xml"]
    doc_root, doc_ns = _extract_ns_and_parse(raw_doc)
    for p_el in doc_root.findall(f".//{W('p')}"):
        _replace_text_in_paragraph(p_el, replacements)

    tbls = doc_root.findall(f".//{W('tbl')}")

    # --- Table #1 (index 0): Table 2.1 Agency x WorkGroup ---
    t21 = ctx["table_2_1"]
    if len(tbls) > 0:
        tbl1 = tbls[0]
        rows = tbl1.findall(f"./{W('tr')}")
        # Rows structure in template:
        # Row 0: header | Row 1..4: data rows (template has 4 agency rows) | Row -2: รวม | Row -1: คิดเป็นร้อยละ
        if len(rows) >= 7:
            header_row = rows[0]
            tmpl_data_row = rows[1]
            total_row = rows[-2]
            pct_row = rows[-1]
            # Remove middle data rows
            for r in rows[1:-2]:
                tbl1.remove(r)
            # Re-insert rows before total_row
            insert_idx = list(tbl1).index(total_row)
            for row_info in t21["rows"]:
                new_r = copy.deepcopy(tmpl_data_row)
                tcs = new_r.findall(f"./{W('tc')}")
                vals = [
                    row_info["agency_full_name"],
                    str(row_info["counts"]["DSN"]) if row_info["counts"]["DSN"] > 0 else "-",
                    str(row_info["counts"]["SVY"]) if row_info["counts"]["SVY"] > 0 else "-",
                    str(row_info["counts"]["DWG"]) if row_info["counts"]["DWG"] > 0 else "-",
                    str(row_info["counts"]["MMP"]) if row_info["counts"]["MMP"] > 0 else "-",
                    str(row_info["total"]) if row_info["total"] > 0 else "-",
                ]
                for i, v in enumerate(vals):
                    if i < len(tcs):
                        _set_cell_text(tcs[i], v)
                tbl1.insert(insert_idx, new_r)
                insert_idx += 1

            # Update total row
            tot_tcs = total_row.findall(f"./{W('tc')}")
            tot_vals = [
                "รวม",
                str(t21["totals"]["DSN"]) if t21["totals"]["DSN"] > 0 else "-",
                str(t21["totals"]["SVY"]) if t21["totals"]["SVY"] > 0 else "-",
                str(t21["totals"]["DWG"]) if t21["totals"]["DWG"] > 0 else "-",
                str(t21["totals"]["MMP"]) if t21["totals"]["MMP"] > 0 else "-",
                str(t21["grand_total"]) if t21["grand_total"] > 0 else "-",
            ]
            for i, v in enumerate(tot_vals):
                if i < len(tot_tcs):
                    _set_cell_text(tot_tcs[i], v)

            # Update percentage row
            pct_tcs = pct_row.findall(f"./{W('tc')}")
            pct_vals = [
                "คิดเป็นร้อยละ",
                f"{t21['pcts']['DSN']:.2f}" if t21["pcts"]["DSN"] > 0 else "-",
                f"{t21['pcts']['SVY']:.2f}" if t21["pcts"]["SVY"] > 0 else "-",
                f"{t21['pcts']['DWG']:.2f}" if t21["pcts"]["DWG"] > 0 else "-",
                f"{t21['pcts']['MMP']:.2f}" if t21["pcts"]["MMP"] > 0 else "-",
                "100.00" if t21["grand_total"] > 0 else "0.00",
            ]
            for i, v in enumerate(pct_vals):
                if i < len(pct_tcs):
                    _set_cell_text(pct_tcs[i], v)

    # --- Table #2 (index 1): Table 2.2 Total vs In Progress vs Completed ---
    t22 = ctx["table_2_2"]
    if len(tbls) > 1:
        tbl2 = tbls[1]
        rows = tbl2.findall(f"./{W('tr')}")
        # Rows 0, 1: headers | Rows 2..5: 4 work groups | Row 6: รวมทั้งหมด
        for idx, g_row in enumerate(t22["rows"]):
            r_idx = 2 + idx
            if r_idx < len(rows) - 1:
                tcs = rows[r_idx].findall(f"./{W('tc')}")
                vals = [
                    g_row["label"],
                    str(g_row["total"]) if g_row["total"] > 0 else "-",
                    f"{g_row['total_pct']:.2f}" if g_row["total"] > 0 else "-",
                    str(g_row["in_progress"]) if g_row["in_progress"] > 0 else "-",
                    f"{g_row['in_progress_pct']:.2f}" if g_row["in_progress"] > 0 else "-",
                    str(g_row["done"]) if g_row["done"] > 0 else "-",
                    f"{g_row['done_pct']:.2f}" if g_row["done"] > 0 else "-",
                ]
                for i, v in enumerate(vals):
                    if i < len(tcs):
                        _set_cell_text(tcs[i], v)
        if len(rows) > 6:
            sum_tcs = rows[6].findall(f"./{W('tc')}")
            gt = t22["grand_total"]
            tot_inp = t22["total_in_progress"]
            tot_dn = t22["total_done"]
            inp_pct = (tot_inp / gt * 100.0) if gt > 0 else 0.0
            dn_pct = (tot_dn / gt * 100.0) if gt > 0 else 0.0
            sum_vals = [
                "รวมทั้งหมด",
                str(gt) if gt > 0 else "0",
                "100.00" if gt > 0 else "0.00",
                str(tot_inp) if tot_inp > 0 else "-",
                f"{inp_pct:.2f}" if tot_inp > 0 else "-",
                str(tot_dn) if tot_dn > 0 else "-",
                f"{dn_pct:.2f}" if tot_dn > 0 else "-",
            ]
            for i, v in enumerate(sum_vals):
                if i < len(sum_tcs):
                    _set_cell_text(sum_tcs[i], v)

    # --- Tables #3, #4, #5, #6 (indices 2, 3, 4, 5): Table 2.3.1 for DSN, SVY, DWG, MMP ---
    for g_idx, wg in enumerate(GROUP_ORDER):
        tbl_idx = 2 + g_idx
        if tbl_idx >= len(tbls):
            break
        tbl = tbls[tbl_idx]
        rows = tbl.findall(f"./{W('tr')}")
        if len(rows) < 2:
            continue
        tmpl_row = rows[1]
        for old_r in rows[1:]:
            tbl.remove(old_r)
        items = ctx["ro_by_group"].get(wg, [])
        if not items:
            blank_r = copy.deepcopy(tmpl_row)
            tcs = blank_r.findall(f"./{W('tc')}")
            vals = ["-", "-", "-", "ไม่มีงานในงวดนี้", "-", "-", "-"]
            for i, v in enumerate(vals):
                if i < len(tcs):
                    _set_cell_text(tcs[i], v)
            tbl.append(blank_r)
        else:
            for idx, item in enumerate(items, start=1):
                new_r = copy.deepcopy(tmpl_row)
                tcs = new_r.findall(f"./{W('tc')}")
                comp_str = item["complete_date_thai"] if item["cum_claimed_pct"] >= 99.999 else "-"
                pct_str = f"{item['cum_claimed_pct']:.0f}" if item["cum_claimed_pct"] > 0 else "-"
                vals = [
                    str(idx),
                    f"{item['ro_number']:03d}",
                    item["request_date_thai"],
                    item["description"],
                    f"{item['contact_name']}\n{item['agency_code']}",
                    comp_str,
                    pct_str,
                ]
                for i, v in enumerate(vals):
                    if i < len(tcs):
                        _set_cell_text(tcs[i], v)
                tbl.append(new_r)

    zdata["word/document.xml"] = _serialize_preserving_root_ns(doc_root, raw_doc, doc_ns)

    # Apply header/footer text replacements
    for name in list(zdata.keys()):
        if re.match(r"word/(header|footer)\d+\.xml$", name):
            raw = zdata[name]
            root, ns_map = _extract_ns_and_parse(raw)
            for p_el in root.findall(f".//{W('p')}"):
                _replace_text_in_paragraph(p_el, replacements)
            zdata[name] = _serialize_preserving_root_ns(root, raw, ns_map)

    # --- Update Chart 1 & embedded Excel (จำนวน & ปริมาณงาน % by 4 work groups) ---
    if "word/embeddings/Microsoft_Excel_Worksheet.xlsx" in zdata and "word/charts/chart1.xml" in zdata:
        ewb = openpyxl.load_workbook(io.BytesIO(zdata["word/embeddings/Microsoft_Excel_Worksheet.xlsx"]))
        ews = ewb.active
        counts_4 = [t21["totals"][g] for g in GROUP_ORDER]
        pcts_4 = [t21["pcts"][g] for g in GROUP_ORDER]
        for idx in range(4):
            ews.cell(2 + idx, 2).value = counts_4[idx]
            ews.cell(2 + idx, 3).value = pcts_4[idx]
        ebuf = io.BytesIO()
        ewb.save(ebuf)
        zdata["word/embeddings/Microsoft_Excel_Worksheet.xlsx"] = ebuf.getvalue()

        raw_c1 = zdata["word/charts/chart1.xml"]
        c1_root, c1_ns = _extract_ns_and_parse(raw_c1)
        _update_chart_cache_series(c1_root, 0, counts_4)
        _update_chart_cache_series(c1_root, 1, pcts_4)
        zdata["word/charts/chart1.xml"] = _serialize_preserving_root_ns(c1_root, raw_c1, c1_ns)

    # --- Update Chart 2 & embedded Worksheet1 (หน่วยงาน x กลุ่มงาน stacked) ---
    if "word/embeddings/Microsoft_Excel_Worksheet1.xlsx" in zdata and "word/charts/chart2.xml" in zdata:
        ewb = openpyxl.load_workbook(io.BytesIO(zdata["word/embeddings/Microsoft_Excel_Worksheet1.xlsx"]))
        ews = ewb.active
        ag_map = {r["agency_code"]: r["counts"] for r in t21["rows"]}
        # Template rows 3..6 correspond to สวก., สอบ., สกบ., กสด. (plus up to 3 extra agency rows)
        template_agencies = ["สวก.", "สอบ.", "สกบ.", "กสด.", "สจก.", "กผภ.", "กคส."]
        chart2_series_vals = {}
        for r_offset, ag in enumerate(template_agencies):
            row_num = 3 + r_offset
            cnts = ag_map.get(ag, {})
            row_vals = [cnts.get(g, 0) or None for g in GROUP_ORDER]
            chart2_series_vals[r_offset] = [cnts.get(g, 0) for g in GROUP_ORDER]
            if r_offset < 4 or ag in ag_map:
                ews.cell(row_num, 1).value = ag
                for g_i, v in enumerate(row_vals):
                    ews.cell(row_num, 2 + g_i).value = v
        ebuf = io.BytesIO()
        ewb.save(ebuf)
        zdata["word/embeddings/Microsoft_Excel_Worksheet1.xlsx"] = ebuf.getvalue()

        raw_c2 = zdata["word/charts/chart2.xml"]
        c2_root, c2_ns = _extract_ns_and_parse(raw_c2)
        # Series 0 is 'NO' (spacer 0.5), Series 1..4 are สวก., สอบ., สกบ., กสด.
        for idx in range(4):
            _update_chart_cache_series(c2_root, 1 + idx, chart2_series_vals.get(idx, [0, 0, 0, 0]))
        zdata["word/charts/chart2.xml"] = _serialize_preserving_root_ns(c2_root, raw_c2, c2_ns)

    # --- Update Chart 3 & embedded Worksheet2 (ส่งงานแล้ว vs งานค้าง) ---
    if "word/embeddings/Microsoft_Excel_Worksheet2.xlsx" in zdata and "word/charts/chart3.xml" in zdata:
        ewb = openpyxl.load_workbook(io.BytesIO(zdata["word/embeddings/Microsoft_Excel_Worksheet2.xlsx"]))
        ews = ewb.active
        done_4 = [r["done"] for r in t22["rows"]]
        inp_4 = [r["in_progress"] for r in t22["rows"]]
        for g_i in range(4):
            ews.cell(3, 2 + g_i).value = done_4[g_i] if done_4[g_i] > 0 else None
            ews.cell(4, 2 + g_i).value = inp_4[g_i] if inp_4[g_i] > 0 else None
        ebuf = io.BytesIO()
        ewb.save(ebuf)
        zdata["word/embeddings/Microsoft_Excel_Worksheet2.xlsx"] = ebuf.getvalue()

        raw_c3 = zdata["word/charts/chart3.xml"]
        c3_root, c3_ns = _extract_ns_and_parse(raw_c3)
        # Series 0 = NO (0.4), Series 1 = ส่งงานแล้ว, Series 2 = งานค้าง
        _update_chart_cache_series(c3_root, 1, done_4)
        _update_chart_cache_series(c3_root, 2, inp_4)
        zdata["word/charts/chart3.xml"] = _serialize_preserving_root_ns(c3_root, raw_c3, c3_ns)

    return _dict_to_docx_bytes(zdata)


def generate_ch2_samples_docx(ctx):
    """Update บทที่2 ตัวอย่างงาน (MNG-DWG).docx with 6-row project cards for every active RO in the period."""
    zdata = _read_zip_to_dict("บทที่2 ตัวอย่างงาน (MNG-DWG).docx")
    replacements = _build_global_text_replacements(ctx)

    raw_doc = zdata["word/document.xml"]
    doc_root, doc_ns = _extract_ns_and_parse(raw_doc)
    body = doc_root.find(W("body"))
    sect_pr = body.find(W("sectPr"))

    # Capture template banner paragraph (index 1: กลุ่มงาน...) and template 6-row table (index 3)
    children = list(body)
    tmpl_banner_p = copy.deepcopy(children[1])
    tmpl_spacer_p = copy.deepcopy(children[2])
    tmpl_card_tbl = copy.deepcopy(children[3])
    # Clean page break paragraph
    page_break_p = ET.Element(W("p"))
    pb_r = ET.SubElement(page_break_p, W("r"))
    ET.SubElement(pb_r, W("br"), {W("type"): "page"})

    # Clear existing body children except sectPr
    for ch in list(body):
        if ch is not sect_pr:
            body.remove(ch)

    end_date_full = format_thai_full_date(ctx["period"]["end_date"])

    all_cards = []
    for wg in GROUP_ORDER:
        for item in ctx["ro_by_group"].get(wg, []):
            all_cards.append((wg, item))

    if not all_cards:
        p = ET.SubElement(body, W("p"))
        _set_paragraph_text(p, "ยังไม่มีรายการใบสั่งงานในงวดนี้")
    else:
        for idx, (wg, item) in enumerate(all_cards):
            if idx > 0:
                body.append(copy.deepcopy(page_break_p))

            # 1. Banner paragraph with work group title
            banner = copy.deepcopy(tmpl_banner_p)
            banner_txt = GROUP_LABELS.get(wg, wg)
            for t in banner.findall(f".//{W('t')}"):
                if t.text and ("กลุ่มงาน" in t.text or "ออกแบบ" in t.text):
                    # Check if full phrase inside single run
                    if "ออกแบบ" in t.text:
                        t.text = banner_txt
                # If split across runs (e.g. "กลุ่มงาน " + "ออกแบบ...") -> consolidate nicely
            for p_in in [banner] + banner.findall(f".//{W('p')}"):
                full_t = "".join(t.text or "" for t in p_in.findall(f"./{W('r')}/{W('t')}"))
                if "กลุ่มงาน" in full_t:
                    ts = p_in.findall(f"./{W('r')}/{W('t')}")
                    if ts:
                        ts[0].text = banner_txt
                        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        for extra_t in ts[1:]:
                            extra_t.text = ""
            body.append(banner)
            body.append(copy.deepcopy(tmpl_spacer_p))

            # 2. 6-row detail card table
            tbl = copy.deepcopy(tmpl_card_tbl)
            rows = tbl.findall(f"./{W('tr')}")
            coord_lines = [item["contact_name"]]
            sub_info = " ".join(x for x in [item.get("contact_sub_agency", ""), item.get("agency_full_name", "")] if x)
            if sub_info:
                coord_lines.append(sub_info)
            if item.get("contact_position"):
                coord_lines.append(item["contact_position"])

            delivered_text = "ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ และจัดส่งให้เจ้าหน้าที่ กทม. เรียบร้อยแล้ว"
            raw_res = (item.get("result_summary") or "").strip()
            if raw_res == delivered_text or raw_res.startswith("ถึงวันที่ "):
                result_str = raw_res
            elif item["cum_claimed_pct"] >= 99.999:
                result_str = delivered_text
            else:
                result_str = f"ถึงวันที่ {end_date_full} ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ {item['cum_claimed_pct']:.0f}%"

            card_values = [
                item["ro_code"],
                "\n".join(coord_lines),
                item["title"] or GROUP_SHORT_LABELS.get(wg, wg),
                item["project_name"] or item["description"],
                item["description"],
                result_str,
            ]
            for r_i, val in enumerate(card_values):
                if r_i < len(rows):
                    tcs = rows[r_i].findall(f"./{W('tc')}")
                    if len(tcs) >= 2:
                        _set_cell_text(tcs[1], val)
            body.append(tbl)

    if sect_pr is not None:
        # Ensure sectPr stays last child
        body.remove(sect_pr)
        body.append(sect_pr)

    zdata["word/document.xml"] = _serialize_preserving_root_ns(doc_root, raw_doc, doc_ns)
    # Apply header/footer replacements back into zdata
    for name in list(zdata.keys()):
        if re.match(r"word/(header|footer)\d+\.xml$", name):
            raw = zdata[name]
            root, ns_map = _extract_ns_and_parse(raw)
            for p_el in root.findall(f".//{W('p')}"):
                _replace_text_in_paragraph(p_el, replacements)
            zdata[name] = _serialize_preserving_root_ns(root, raw, ns_map)

    return _dict_to_docx_bytes(zdata)


def generate_ch3_docx(ctx):
    """Update บทที่ 3.docx (Unfinished/Carried-over work orders for next period)."""
    zdata = _read_zip_to_dict("บทที่ 3.docx")
    replacements = _build_global_text_replacements(ctx)

    raw_doc = zdata["word/document.xml"]
    doc_root, doc_ns = _extract_ns_and_parse(raw_doc)
    body = doc_root.find(W("body"))
    body_children = list(body)

    # First replace global period/date strings
    for p_el in doc_root.findall(f".//{W('p')}"):
        _replace_text_in_paragraph(p_el, replacements)

    unfinished = ctx["unfinished_end"]
    long_sd = format_thai_full_date(ctx["period"]["start_date"])
    long_ed = format_thai_full_date(ctx["period"]["end_date"])

    # Locate section 3.1 intro paragraph (P4) and section 3.2 heading (P16)
    idx_31 = None
    idx_32 = None
    tmpl_summary_p = None
    tmpl_cat_heading_p = None
    tmpl_item_p = None

    for i, ch in enumerate(body_children):
        txt = "".join(ch.itertext()).strip()
        if "ผลการดำเนินงานตั้งแต่วันที่" in txt:
            idx_31 = i
            tmpl_summary_p = copy.deepcopy(ch)
        elif txt == "กลุ่มงานสำรวจ" and tmpl_cat_heading_p is None:
            tmpl_cat_heading_p = copy.deepcopy(ch)
        elif "(Ro." in txt and tmpl_item_p is None:
            tmpl_item_p = copy.deepcopy(ch)
        elif txt.startswith("3.2"):
            idx_32 = i

    if idx_31 is not None and idx_32 is not None and tmpl_summary_p is not None:
        # Remove dynamic paragraphs between idx_31 and idx_32 (inclusive of idx_31)
        to_remove = body_children[idx_31:idx_32]
        insert_pos = list(body).index(to_remove[0])
        for el in to_remove:
            body.remove(el)

        new_els = []
        p_sum = copy.deepcopy(tmpl_summary_p)
        _set_paragraph_text(
            p_sum,
            f"ผลการดำเนินงานตั้งแต่วันที่ {long_sd} ถึง วันที่ {long_ed} มีงานที่อยู่ระหว่างดำเนินการยังไม่แล้วเสร็จ ที่จะต้องดำเนินการในงวดถัดไปทั้งหมด {len(unfinished)} รายการ"
        )
        new_els.append(p_sum)

        # Group counts summary
        for wg in GROUP_ORDER:
            cnt = sum(1 for x in unfinished if x["work_group"] == wg)
            if cnt > 0 and tmpl_cat_heading_p is not None:
                p_cnt = copy.deepcopy(tmpl_cat_heading_p)
                _set_paragraph_text(p_cnt, f"{GROUP_LABELS[wg]} จำนวน {cnt} รายการ")
                new_els.append(p_cnt)

        # Detailed bullet list per group
        for wg in GROUP_ORDER:
            items_wg = [x for x in unfinished if x["work_group"] == wg]
            if not items_wg:
                continue
            if tmpl_cat_heading_p is not None:
                p_hd = copy.deepcopy(tmpl_cat_heading_p)
                _set_paragraph_text(p_hd, GROUP_LABELS[wg])
                new_els.append(p_hd)
            for item in items_wg:
                p_it = copy.deepcopy(tmpl_item_p if tmpl_item_p is not None else tmpl_summary_p)
                _set_paragraph_text(
                    p_it,
                    f"({item['ro_code']}) {item['description']} (ดำเนินการแล้วเสร็จ {item['cum_claimed_pct']:.0f}%)"
                )
                new_els.append(p_it)

        if not unfinished:
            p_none = copy.deepcopy(tmpl_item_p if tmpl_item_p is not None else tmpl_summary_p)
            _set_paragraph_text(p_none, "- ไม่มีงานคงค้างในงวดนี้ (ดำเนินการแล้วเสร็จครบทุกรายการ) -")
            new_els.append(p_none)

        for offset, el in enumerate(new_els):
            body.insert(insert_pos + offset, el)

    zdata["word/document.xml"] = _serialize_preserving_root_ns(doc_root, raw_doc, doc_ns)

    for name in list(zdata.keys()):
        if re.match(r"word/(header|footer)\d+\.xml$", name):
            raw = zdata[name]
            root, ns_map = _extract_ns_and_parse(raw)
            for p_el in root.findall(f".//{W('p')}"):
                _replace_text_in_paragraph(p_el, replacements)
            zdata[name] = _serialize_preserving_root_ns(root, raw, ns_map)

    return _dict_to_docx_bytes(zdata)


def generate_ch4_docx(ctx):
    """Update บทที่ 4 สรุปมูลค่าผลงานที่ดำเนินการ.docx (Table 4.1, Table 4.2, and Chart 1)."""
    zdata = _read_zip_to_dict("บทที่ 4 สรุปมูลค่าผลงานที่ดำเนินการ.docx")
    replacements = _build_global_text_replacements(ctx)

    raw_doc = zdata["word/document.xml"]
    doc_root, doc_ns = _extract_ns_and_parse(raw_doc)
    for p_el in doc_root.findall(f".//{W('p')}"):
        _replace_text_in_paragraph(p_el, replacements)

    tbls = doc_root.findall(f".//{W('tbl')}")
    t41 = ctx["table_4_1"]
    t42 = ctx["table_4_2"]

    # --- Table #1 (index 0): Table 4.1 Value by 4 Work Groups ---
    if len(tbls) > 0:
        tbl1 = tbls[0]
        rows = tbl1.findall(f"./{W('tr')}")
        # Rows 0,1: headers | Rows 2..5: 4 groups | Row 6: รวม
        for idx, r_info in enumerate(t41["rows"]):
            if 2 + idx < len(rows):
                tcs = rows[2 + idx].findall(f"./{W('tc')}")
                vals = [
                    r_info["label"],
                    f"{r_info['this_value']:,.0f}",
                    f"{r_info['this_pct']:.2f}",
                    f"{r_info['cum_value']:,.0f}",
                    f"{r_info['cum_pct']:.2f}",
                ]
                for i, v in enumerate(vals):
                    if i < len(tcs):
                        _set_cell_text(tcs[i], v)
        if len(rows) > 6:
            sum_tcs = rows[6].findall(f"./{W('tc')}")
            sum_vals = [
                "รวม",
                f"{t41['total_this_value']:,.0f}",
                "100.00" if t41["total_this_value"] > 0 else "0.00",
                f"{t41['total_cum_value']:,.0f}",
                "100.00" if t41["total_cum_value"] > 0 else "0.00",
            ]
            for i, v in enumerate(sum_vals):
                if i < len(sum_tcs):
                    _set_cell_text(sum_tcs[i], v)

    # --- Table #2 (index 1): Table 4.2 Period-by-period contract vs achieved ---
    if len(tbls) > 1 and t42:
        tbl2 = tbls[1]
        rows = tbl2.findall(f"./{W('tr')}")
        if len(rows) >= 2:
            tmpl_data_row = copy.deepcopy(rows[1])
            for old_r in rows[1:]:
                tbl2.remove(old_r)
            for row_info in t42:
                new_r = copy.deepcopy(tmpl_data_row)
                tcs = new_r.findall(f"./{W('tc')}")
                vals = [
                    str(row_info["period_no"]),
                    f"{row_info['contract_amount']:,.2f}",
                    f"{row_info['cum_contract']:,.2f}",
                    f"{row_info['achieved_value']:,.0f}",
                    f"{row_info['cum_achieved']:,.0f}",
                ]
                for i, v in enumerate(vals):
                    if i < len(tcs):
                        _set_cell_text(tcs[i], v)
                tbl2.append(new_r)

    zdata["word/document.xml"] = _serialize_preserving_root_ns(doc_root, raw_doc, doc_ns)

    for name in list(zdata.keys()):
        if re.match(r"word/(header|footer)\d+\.xml$", name):
            raw = zdata[name]
            root, ns_map = _extract_ns_and_parse(raw)
            for p_el in root.findall(f".//{W('p')}"):
                _replace_text_in_paragraph(p_el, replacements)
            zdata[name] = _serialize_preserving_root_ns(root, raw, ns_map)

    # --- Update Chart 1 & embedded Worksheet (Contract vs Achieved across 11 periods) ---
    if "word/embeddings/Microsoft_Excel_Worksheet.xlsx" in zdata and "word/charts/chart1.xml" in zdata:
        ewb = openpyxl.load_workbook(io.BytesIO(zdata["word/embeddings/Microsoft_Excel_Worksheet.xlsx"]))
        ews = ewb.active

        total_periods = ctx["project"]["total_periods"]
        pno = ctx["period"]["period_no"]
        all_p = ctx["all_periods"]
        t42_by_pno = {r["period_no"]: r for r in t42}

        s_contract = []
        s_achieved = []
        s_cum_contract = []
        s_cum_achieved = []

        running_c = 0.0
        for pn in range(1, total_periods + 1):
            p_def = next((x for x in all_p if x["period_no"] == pn), None)
            c_amt = float(p_def["contract_amount"]) if p_def else float(ctx["project"]["monthly_billing"])
            running_c += c_amt
            s_contract.append(round(c_amt, 2))
            s_cum_contract.append(round(running_c, 2))

            row_excel = 1 + pn
            ews.cell(row_excel, 1).value = pn
            ews.cell(row_excel, 2).value = round(c_amt, 2)
            ews.cell(row_excel, 3).value = round(running_c, 2)

            if pn in t42_by_pno and pn <= pno:
                ach = round(t42_by_pno[pn]["achieved_value"])
                cach = round(t42_by_pno[pn]["cum_achieved"])
                s_achieved.append(ach)
                s_cum_achieved.append(cach)
                ews.cell(row_excel, 4).value = ach
                ews.cell(row_excel, 5).value = cach
            else:
                s_achieved.append(None)
                s_cum_achieved.append(None)
                ews.cell(row_excel, 4).value = None
                ews.cell(row_excel, 5).value = None

        ebuf = io.BytesIO()
        ewb.save(ebuf)
        zdata["word/embeddings/Microsoft_Excel_Worksheet.xlsx"] = ebuf.getvalue()

        raw_c1 = zdata["word/charts/chart1.xml"]
        c1_root, c1_ns = _extract_ns_and_parse(raw_c1)
        # Series order in chart1.xml: 0 = contract_amount, 1 = achieved_value, 2 = cum_contract, 3 = cum_achieved
        _update_chart_cache_series(c1_root, 0, s_contract)
        _update_chart_cache_series(c1_root, 1, [v for v in s_achieved if v is not None])
        _update_chart_cache_series(c1_root, 2, s_cum_contract[:pno])
        _update_chart_cache_series(c1_root, 3, [v for v in s_cum_achieved if v is not None])
        zdata["word/charts/chart1.xml"] = _serialize_preserving_root_ns(c1_root, raw_c1, c1_ns)

    return _dict_to_docx_bytes(zdata)


def _ooxml_to_bytes(root, ns_map):
    for prefix, uri in ns_map.items():
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass
    xml_body = ET.tostring(root, encoding="unicode")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml_body).encode("utf-8")


def _add_styled_run(p_el, text, size_half_pt=30, bold=False, color=None, font_name="TH Sarabun New"):
    r_el = ET.SubElement(p_el, W("r"))
    rpr = ET.SubElement(r_el, W("rPr"))
    ET.SubElement(rpr, W("rFonts"), {
        W("ascii"): font_name,
        W("hAnsi"): font_name,
        W("cs"): font_name,
    })
    if bold:
        ET.SubElement(rpr, W("b"))
        ET.SubElement(rpr, W("bCs"))
    if color:
        ET.SubElement(rpr, W("color"), {W("val"): color})
    ET.SubElement(rpr, W("sz"), {W("val"): str(size_half_pt)})
    ET.SubElement(rpr, W("szCs"), {W("val"): str(size_half_pt)})
    t_el = ET.SubElement(r_el, W("t"))
    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_el.text = str(text)
    return r_el


def _add_styled_p(parent, text="", align=None, space_before=0, space_after=80, line=276,
                  size_half_pt=30, bold=False, color=None, indent_left=0, border_bottom_color=None):
    p_el = ET.SubElement(parent, W("p"))
    ppr = ET.SubElement(p_el, W("pPr"))
    if border_bottom_color:
        pbdr = ET.SubElement(ppr, W("pBdr"))
        ET.SubElement(pbdr, W("bottom"), {
            W("val"): "single", W("sz"): "4", W("space"): "4", W("color"): border_bottom_color
        })
    ET.SubElement(ppr, W("spacing"), {
        W("before"): str(space_before),
        W("after"): str(space_after),
        W("line"): str(line),
        W("lineRule"): "auto",
    })
    if indent_left:
        ET.SubElement(ppr, W("ind"), {W("left"): str(indent_left)})
    if align:
        ET.SubElement(ppr, W("jc"), {W("val"): align})
    if text != "":
        _add_styled_run(p_el, text, size_half_pt=size_half_pt, bold=bold, color=color)
    return p_el


def _add_styled_tc(tr_el, width_dxa, lines, align="left", fill=None, bold=False,
                   text_color=None, size_half_pt=28):
    tc = ET.SubElement(tr_el, W("tc"))
    tcpr = ET.SubElement(tc, W("tcPr"))
    ET.SubElement(tcpr, W("tcW"), {W("w"): str(width_dxa), W("type"): "dxa"})
    if fill:
        ET.SubElement(tcpr, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): fill})
    tcmar = ET.SubElement(tcpr, W("tcMar"))
    ET.SubElement(tcmar, W("top"), {W("w"): "80", W("type"): "dxa"})
    ET.SubElement(tcmar, W("left"), {W("w"): "110", W("type"): "dxa"})
    ET.SubElement(tcmar, W("bottom"), {W("w"): "80", W("type"): "dxa"})
    ET.SubElement(tcmar, W("right"), {W("w"): "110", W("type"): "dxa"})
    ET.SubElement(tcpr, W("vAlign"), {W("val"): "center"})

    line_list = lines if isinstance(lines, list) else [lines]
    if not line_list:
        line_list = [""]
    for idx, ln in enumerate(line_list):
        if isinstance(ln, dict):
            ln_txt = ln.get("text", "")
            ln_bold = ln.get("bold", bold)
            ln_color = ln.get("color", text_color)
            ln_sz = ln.get("size", size_half_pt)
        else:
            ln_txt = str(ln)
            ln_bold = bold
            ln_color = text_color
            ln_sz = size_half_pt
        _add_styled_p(
            tc,
            text=ln_txt,
            align=align,
            space_before=0,
            space_after=20 if idx < len(line_list) - 1 else 0,
            line=240,
            size_half_pt=ln_sz,
            bold=ln_bold,
            color=ln_color,
        )
    return tc


def generate_committee_docx(ctx):
    """Generate standalone Word (.docx) page for Inspection Committee members active in this period."""
    pno = ctx["period"]["period_no"]
    proj = ctx["project"]
    committee = ctx.get("committee")

    # 1. [Content_Types].xml
    ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    ct_root = ET.Element(f"{{{ct_ns}}}Types")
    ET.SubElement(ct_root, f"{{{ct_ns}}}Default", {
        "Extension": "rels",
        "ContentType": "application/vnd.openxmlformats-package.relationships+xml",
    })
    ET.SubElement(ct_root, f"{{{ct_ns}}}Default", {
        "Extension": "xml",
        "ContentType": "application/xml",
    })
    for part_name, ctype in [
        ("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
        ("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"),
        ("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
    ]:
        ET.SubElement(ct_root, f"{{{ct_ns}}}Override", {"PartName": part_name, "ContentType": ctype})

    # 2. _rels/.rels
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    root_rels = ET.Element(f"{{{rel_ns}}}Relationships")
    ET.SubElement(root_rels, f"{{{rel_ns}}}Relationship", {
        "Id": "rId1",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        "Target": "word/document.xml",
    })

    # 3. word/_rels/document.xml.rels
    doc_rels = ET.Element(f"{{{rel_ns}}}Relationships")
    ET.SubElement(doc_rels, f"{{{rel_ns}}}Relationship", {
        "Id": "rId1",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
        "Target": "header1.xml",
    })
    ET.SubElement(doc_rels, f"{{{rel_ns}}}Relationship", {
        "Id": "rId2",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        "Target": "styles.xml",
    })

    # 4. word/styles.xml
    styles_root = ET.Element(W("styles"))
    doc_defs = ET.SubElement(styles_root, W("docDefaults"))
    rpr_def = ET.SubElement(doc_defs, W("rPrDefault"))
    rpr_inner = ET.SubElement(rpr_def, W("rPr"))
    ET.SubElement(rpr_inner, W("rFonts"), {
        W("ascii"): "TH Sarabun New",
        W("hAnsi"): "TH Sarabun New",
        W("cs"): "TH Sarabun New",
    })
    ET.SubElement(rpr_inner, W("sz"), {W("val"): "32"})
    ET.SubElement(rpr_inner, W("szCs"), {W("val"): "32"})
    st_norm = ET.SubElement(styles_root, W("style"), {
        W("type"): "paragraph",
        W("default"): "1",
        W("styleId"): "Normal",
    })
    ET.SubElement(st_norm, W("name"), {W("val"): "Normal"})

    # 5. word/header1.xml
    hdr_root = ET.Element(W("hdr"))
    _add_styled_p(
        hdr_root,
        text=f"รายงานความก้าวหน้างวดที่ {pno} ({ctx['date_range_short']})",
        align="right",
        space_before=0,
        space_after=40,
        size_half_pt=28,
        color="64748B",
        border_bottom_color="CBD5E1",
    )

    # 6. word/document.xml
    doc_root = ET.Element(W("document"))
    body = ET.SubElement(doc_root, W("body"))

    _add_styled_p(
        body,
        text="รายชื่อคณะกรรมการตรวจรับพัสดุในงานจ้างที่ปรึกษา",
        align="center",
        space_before=0,
        space_after=40,
        size_half_pt=36,
        bold=True,
        color="1E3A8A",
    )
    _add_styled_p(
        body,
        text=proj["name"],
        align="center",
        space_before=0,
        space_after=40,
        size_half_pt=32,
        bold=True,
        color="0F172A",
    )
    _add_styled_p(
        body,
        text=f"รายงานผลการดำเนินงานประจำเดือน งวดที่ {pno} ({ctx['date_range_long']})",
        align="center",
        space_before=0,
        space_after=160,
        size_half_pt=30,
        color="475569",
    )

    if committee:
        ref_txt = f"อ้างอิง: {committee.get('order_no') or '-'}"
        if committee.get("order_date"):
            ref_txt += f"  สั่ง ณ วันที่ {committee.get('order_date_thai', '-')}"
        _add_styled_p(body, text=ref_txt, align="left", space_before=40, space_after=40, size_half_pt=30, bold=True)
        if committee.get("order_subject"):
            _add_styled_p(
                body,
                text=f"เรื่อง: {committee['order_subject']}",
                align="left",
                space_before=0,
                space_after=140,
                size_half_pt=28,
                color="334155",
            )

        col_widths = [750, 2650, 4054, 1900]
        tbl = ET.SubElement(body, W("tbl"))
        tblpr = ET.SubElement(tbl, W("tblPr"))
        ET.SubElement(tblpr, W("tblW"), {W("w"): str(sum(col_widths)), W("type"): "dxa"})
        ET.SubElement(tblpr, W("tblLayout"), {W("type"): "fixed"})
        borders = ET.SubElement(tblpr, W("tblBorders"))
        for b_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
            ET.SubElement(borders, W(b_name), {
                W("val"): "single", W("sz"): "4", W("space"): "0", W("color"): "BFBFBF"
            })

        tbl_grid = ET.SubElement(tbl, W("tblGrid"))
        for cw in col_widths:
            ET.SubElement(tbl_grid, W("gridCol"), {W("w"): str(cw)})

        # Header row
        tr_hdr = ET.SubElement(tbl, W("tr"))
        trpr_hdr = ET.SubElement(tr_hdr, W("trPr"))
        ET.SubElement(trpr_hdr, W("tblHeader"))
        ET.SubElement(trpr_hdr, W("cantSplit"))
        for cw, title, al in zip(
            col_widths,
            ["ลำดับ", "ชื่อ - สกุล", "ตำแหน่ง / สังกัด", "ตำแหน่งในคณะกรรมการ"],
            ["center", "left", "left", "center"],
        ):
            _add_styled_tc(tr_hdr, cw, title, align=al, fill="1E3A8A", bold=True, text_color="FFFFFF", size_half_pt=30)

        members = committee.get("members") or []
        if not members:
            tr_empty = ET.SubElement(tbl, W("tr"))
            trpr_e = ET.SubElement(tr_empty, W("trPr"))
            ET.SubElement(trpr_e, W("cantSplit"))
            for cw, val in zip(col_widths, ["-", "ยังไม่มีรายชื่อกรรมการในชุดคำสั่งนี้", "-", "-"]):
                _add_styled_tc(tr_empty, cw, val, align="center", size_half_pt=28)
        else:
            for idx, m in enumerate(members, start=1):
                tr_m = ET.SubElement(tbl, W("tr"))
                trpr_m = ET.SubElement(tr_m, W("trPr"))
                ET.SubElement(trpr_m, W("cantSplit"))
                fill_hex = "FFFFFF" if idx % 2 == 1 else "F8FAFC"
                role_txt = (m.get("role") or "กรรมการ").strip()
                is_chair = "ประธาน" in role_txt

                pos_txt = (m.get("position_text") or "").strip()
                ag_txt = (m.get("agency_text") or "").strip()
                pos_lines = []
                if pos_txt:
                    pos_lines.append({"text": pos_txt, "bold": False, "color": "0F172A", "size": 28})
                if ag_txt and not pos_txt.endswith(ag_txt) and ag_txt != pos_txt:
                    pos_lines.append({"text": ag_txt, "bold": False, "color": "475569", "size": 26})
                if not pos_lines:
                    pos_lines = ["-"]

                _add_styled_tc(tr_m, col_widths[0], str(idx), align="center", fill=fill_hex, size_half_pt=28)
                _add_styled_tc(tr_m, col_widths[1], m.get("full_name") or "-", align="left", fill=fill_hex, bold=is_chair, size_half_pt=28)
                _add_styled_tc(tr_m, col_widths[2], pos_lines, align="left", fill=fill_hex, size_half_pt=28)
                _add_styled_tc(
                    tr_m,
                    col_widths[3],
                    role_txt,
                    align="center",
                    fill=fill_hex,
                    bold=is_chair,
                    text_color="1E3A8A" if is_chair else "0F172A",
                    size_half_pt=28,
                )

        if committee.get("duties"):
            _add_styled_p(body, text="อำนาจและหน้าที่", align="left", space_before=180, space_after=40, size_half_pt=30, bold=True)
            _add_styled_p(body, text=committee["duties"], align="left", space_before=0, space_after=160, size_half_pt=28, indent_left=360)

        if committee.get("signer_name") or committee.get("signer_position"):
            if committee.get("order_date"):
                _add_styled_p(
                    body,
                    text=f"สั่ง ณ วันที่ {committee.get('order_date_thai', '-')}",
                    align="right",
                    space_before=160,
                    space_after=120,
                    size_half_pt=28,
                )
            if committee.get("signer_name"):
                _add_styled_p(
                    body,
                    text=f"({committee['signer_name']})",
                    align="right",
                    space_before=40,
                    space_after=20,
                    size_half_pt=28,
                    bold=True,
                )
            if committee.get("signer_position"):
                _add_styled_p(
                    body,
                    text=committee["signer_position"],
                    align="right",
                    space_before=0,
                    space_after=40,
                    size_half_pt=28,
                    color="334155",
                )
    else:
        _add_styled_p(
            body,
            text=f'ยังไม่ได้ระบุรายชื่อคณะกรรมการตรวจรับสำหรับโครงการ {proj["code"]} งวดที่ {pno} (กรุณาเพิ่มข้อมูลในหน้า "5. ตั้งค่า > คณะกรรมการตรวจรับ")',
            align="center",
            space_before=240,
            space_after=120,
            size_half_pt=30,
            color="B45309",
        )

    sect_pr = ET.SubElement(body, W("sectPr"))
    ET.SubElement(sect_pr, W("headerReference"), {W("type"): "default", R("id"): "rId1"})
    ET.SubElement(sect_pr, W("pgSz"), {W("w"): "11906", W("h"): "16838", W("code"): "9"})
    ET.SubElement(sect_pr, W("pgMar"), {
        W("top"): "1440",
        W("right"): "1134",
        W("bottom"): "1440",
        W("left"): "1418",
        W("header"): "720",
        W("footer"): "720",
        W("gutter"): "0",
    })

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _ooxml_to_bytes(ct_root, {"": ct_ns}))
        zf.writestr("_rels/.rels", _ooxml_to_bytes(root_rels, {"": rel_ns}))
        zf.writestr("word/_rels/document.xml.rels", _ooxml_to_bytes(doc_rels, {"": rel_ns}))
        zf.writestr("word/styles.xml", _ooxml_to_bytes(styles_root, {"w": NS_W}))
        zf.writestr("word/header1.xml", _ooxml_to_bytes(hdr_root, {"w": NS_W}))
        zf.writestr("word/document.xml", _ooxml_to_bytes(doc_root, {"w": NS_W, "r": NS_R}))
    return buf.getvalue()


def generate_all_word_reports(ctx):
    pno = ctx["period"]["period_no"]
    code = ctx["project"]["code"]
    return {
        f"สารบัญ_{code}-งวด{pno}.docx": generate_toc_docx(ctx),
        f"รายชื่อคณะกรรมการตรวจรับ_{code}-งวด{pno}.docx": generate_committee_docx(ctx),
        f"บทที่2_ตารางรายละเอียดงาน_{code}-งวด{pno}.docx": generate_ch2_tables_docx(ctx),
        f"บทที่2_ตัวอย่างงาน_{code}-งวด{pno}.docx": generate_ch2_samples_docx(ctx),
        f"บทที่3_งานงวดถัดไป_{code}-งวด{pno}.docx": generate_ch3_docx(ctx),
        f"บทที่4_สรุปมูลค่าผลงาน_{code}-งวด{pno}.docx": generate_ch4_docx(ctx),
    }
