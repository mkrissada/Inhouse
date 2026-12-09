import ctypes
import io
import json
import mimetypes
import os
import re
import sys
import threading
import time
import urllib.parse
import urllib.request
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from db import (
    get_conn, init_db, seed_default_unit_rates, ensure_dsn_unit_rates, seed_default_assignees, seed_default_work_titles,
    seed_default_committees, compose_member_full_name, get_committee_order_detail, get_period_context,
    split_assignees, join_assignees,
    calculate_boq_item_raw, calculate_boq_item_total, apply_dsn_discount, normalize_agency, get_agency_full_name,
    THAI_MONTHS_SHORT, build_date_range_long, build_date_range_short
)
from word_exporter import (
    generate_all_word_reports, generate_toc_docx, generate_committee_docx, generate_ch2_tables_docx,
    generate_ch2_samples_docx, generate_ch3_docx, generate_ch4_docx
)
from excel_exporter import (
    generate_all_excel_reports, generate_summary_report_excel,
    generate_ro_master_excel, generate_valuation_excel, generate_schedule_excel
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")


def _parse_json_body(handler):
    length = int(handler.headers.get("Content-Length", "0") or 0)
    if length == 0:
        return {}
    raw = handler.rfile.read(length)
    return json.loads(raw.decode("utf-8"))


def _auto_balance_items(ctx, target_amount):
    """Adjust claimed_pct (in 5% steps for DSN/SVY) or defer new items to match target_amount."""
    items = []
    for it in ctx["simulator_items"]:
        items.append({
            "work_order_id": it["work_order_id"],
            "ro_number": it["ro_number"],
            "ro_code": it["ro_code"],
            "work_group": it["work_group"],
            "estimated_value": float(it["estimated_value"]),
            "prev_claimed_pct": float(it["prev_claimed_pct"]),
            "remaining_pct": float(it["remaining_pct"]),
            "claimed_pct": float(it["claimed_pct"]),
            "claimed_value": float(it["claimed_value"]),
            "is_deferred": int(it["is_deferred"]),
            "is_new": bool(it["is_new"]),
            "note": it["note"],
        })

    def total_val():
        return sum(x["claimed_value"] for x in items if not x["is_deferred"])

    # Prioritize adjusting DSN & SVY with substantial estimated value in 5% steps
    adjustable = [
        x for x in items
        if x["estimated_value"] > 0 and x["remaining_pct"] > 0 and x["work_group"] in ("DSN", "SVY")
    ]
    # Sort adjustable: larger value first
    adjustable.sort(key=lambda x: (-x["is_new"], -x["estimated_value"]))

    step_pct = 5.0
    max_iters = 400
    iters = 0

    while iters < max_iters:
        iters += 1
        cur_tot = total_val()
        diff = target_amount - cur_tot
        if abs(diff) < 15000.0:
            break

        best_candidate = None
        best_new_diff = abs(diff)

        if diff < 0:
            # Need to reduce total
            for x in adjustable:
                if x["is_deferred"] or x["claimed_pct"] <= 0:
                    continue
                delta_pct = min(step_pct, x["claimed_pct"])
                new_pct = max(0.0, round(x["claimed_pct"] - delta_pct, 2))
                new_val = round(x["estimated_value"] * (new_pct / 100.0), 2)
                delta_val = new_val - x["claimed_value"]
                cand_diff = abs(target_amount - (cur_tot + delta_val))
                if cand_diff < best_new_diff:
                    best_new_diff = cand_diff
                    best_candidate = (x, new_pct, new_val, 1 if new_pct == 0 and x["is_new"] else 0)
            if best_candidate is None:
                # Try deferring any non-deferred zero/small items or reducing remaining smaller items
                for x in sorted([i for i in items if not i["is_deferred"] and i["claimed_value"] > 0], key=lambda k: (not k["is_new"], k["claimed_value"])):
                    cand_diff = abs(target_amount - (cur_tot - x["claimed_value"]))
                    if cand_diff < best_new_diff:
                        best_new_diff = cand_diff
                        best_candidate = (x, 0.0, 0.0, 1)
                        break
        else:
            # Need to increase total
            for x in sorted(adjustable, key=lambda k: (k["is_new"], -k["estimated_value"])):
                if x["claimed_pct"] >= x["remaining_pct"] - 0.01:
                    continue
                delta_pct = min(step_pct, x["remaining_pct"] - x["claimed_pct"])
                new_pct = min(x["remaining_pct"], round(x["claimed_pct"] + delta_pct, 2))
                new_val = round(x["estimated_value"] * (new_pct / 100.0), 2)
                delta_val = new_val - x["claimed_value"] if not x["is_deferred"] else new_val
                cand_diff = abs(target_amount - (cur_tot + delta_val))
                if cand_diff < best_new_diff:
                    best_new_diff = cand_diff
                    best_candidate = (x, new_pct, new_val, 0)
            if best_candidate is None:
                # Undefer / claim DWG or MMP items remaining
                for x in sorted([i for i in items if i["remaining_pct"] > i["claimed_pct"] and i["estimated_value"] > 0], key=lambda k: -k["estimated_value"]):
                    new_pct = x["remaining_pct"]
                    new_val = round(x["estimated_value"] * (new_pct / 100.0), 2)
                    delta_val = new_val - (0.0 if x["is_deferred"] else x["claimed_value"])
                    cand_diff = abs(target_amount - (cur_tot + delta_val))
                    if cand_diff < best_new_diff:
                        best_new_diff = cand_diff
                        best_candidate = (x, new_pct, new_val, 0)
                        break

        if best_candidate is None:
            break

        x, npct, nval, ndef = best_candidate
        x["claimed_pct"] = npct
        x["claimed_value"] = 0.0 if ndef else nval
        x["is_deferred"] = ndef

    return {
        "target_amount": round(target_amount, 2),
        "achieved_value": round(total_val(), 2),
        "difference": round(total_val() - target_amount, 2),
        "items": items,
    }


def _log_contact_history(conn, contact_id, agency_code, sub_agency="", position="", effective_date="", note=""):
    ag = normalize_agency(agency_code or "สวก.")
    conn.execute("""
        INSERT INTO contact_history (contact_id, agency_code, agency_full_name, sub_agency, position, effective_date, note)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        contact_id,
        ag,
        get_agency_full_name(ag),
        (sub_agency or "").strip(),
        (position or "").strip(),
        (effective_date or "").strip(),
        (note or "").strip(),
    ))


def _ensure_contact_exists(conn, contact_name, agency_code, sub_agency=""):
    name = (contact_name or "").strip()
    if not name:
        return False, None, ""
    cur = conn.cursor()
    existing = cur.execute(
        "SELECT id, position FROM contacts WHERE TRIM(display_name) = ?",
        (name,),
    ).fetchone()
    if existing:
        return False, existing["id"], (existing["position"] or "")
    ag = normalize_agency(agency_code or "สวก.")
    clean = name
    prefix = ""
    for pfx in ("นางสาว", "คุณ", "นาย", "นาง"):
        if clean.startswith(pfx):
            prefix = pfx
            clean = clean[len(pfx):].strip()
            break
    parts = clean.split(None, 1)
    first_name = parts[0] if parts else name
    last_name = parts[1] if len(parts) > 1 else ""
    cur.execute("""
        INSERT INTO contacts (prefix, first_name, last_name, display_name, agency_code, agency_full_name, sub_agency, position)
        VALUES (?, ?, ?, ?, ?, ?, ?, '')
    """, (prefix, first_name, last_name, name, ag, get_agency_full_name(ag), (sub_agency or "").strip()))
    cid = cur.lastrowid
    _log_contact_history(conn, cid, ag, sub_agency, "", "", "สร้างรายชื่อจากการเปิดใบสั่งงาน")
    return True, cid, ""


def _update_ro_number_safely(conn, proj_id, wo_id, new_ro_no):
    """Move wo_id to new_ro_no without triggering UNIQUE(project_id, ro_number) collisions."""
    cur = conn.cursor()
    row = cur.execute("SELECT ro_number FROM work_orders WHERE id = ? AND project_id = ?", (wo_id, proj_id)).fetchone()
    if not row:
        return
    old_ro_no = int(row["ro_number"])
    new_ro_no = max(1, int(new_ro_no))
    if old_ro_no == new_ro_no:
        return

    conflict = cur.execute(
        "SELECT id FROM work_orders WHERE project_id = ? AND ro_number = ? AND id != ?",
        (proj_id, new_ro_no, wo_id),
    ).fetchone()
    if not conflict:
        cur.execute("UPDATE work_orders SET ro_number = ? WHERE id = ?", (new_ro_no, wo_id))
        return

    others = cur.execute(
        "SELECT id, ro_number FROM work_orders WHERE project_id = ? AND id != ? ORDER BY ro_number ASC",
        (proj_id, wo_id),
    ).fetchall()

    updates = [(wo_id, new_ro_no)]
    if old_ro_no > 0 and old_ro_no < new_ro_no:
        # Moving later: pull items in (old_ro_no, new_ro_no] down by 1 unless blocked
        occupied = {int(r["ro_number"]) for r in others}
        for r in others:
            rno = int(r["ro_number"])
            if old_ro_no < rno <= new_ro_no:
                target = rno - 1
                while target in occupied and target >= old_ro_no:
                    target -= 1
                occupied.discard(rno)
                occupied.add(target)
                updates.append((r["id"], target))
    else:
        # Moving earlier: push contiguous colliding items >= new_ro_no up by 1
        next_free = new_ro_no + 1
        for r in others:
            rno = int(r["ro_number"])
            if rno < new_ro_no:
                continue
            if rno < next_free:
                updates.append((r["id"], next_free))
                next_free += 1
            else:
                break

    # Apply via negative temporary offsets to avoid intermediate UNIQUE constraint errors
    for uid, _ in updates:
        cur.execute("UPDATE work_orders SET ro_number = ? WHERE id = ?", (-uid - 1000000, uid))
    for uid, final_no in updates:
        cur.execute("UPDATE work_orders SET ro_number = ? WHERE id = ?", (final_no, uid))


def _compute_min_actual_pct(conn, wo_row, ref_period_no):
    if not ref_period_no:
        return 0.0
    prev_claimed = conn.execute("""
        SELECT COALESCE(SUM(pc.claimed_pct), 0)
        FROM period_claims pc
        JOIN periods p ON p.id = pc.period_id
        WHERE pc.work_order_id = ? AND p.period_no < ?
    """, (wo_row["id"], int(ref_period_no))).fetchone()[0]
    prev_claimed = min(100.0, round(float(prev_claimed or 0.0), 2))
    if prev_claimed > 0:
        return prev_claimed
    if int(wo_row["created_period_no"] or 1) < int(ref_period_no) and 0 < float(wo_row["actual_pct"] or 0) < 100:
        return round(float(wo_row["actual_pct"]), 2)
    return 0.0


def _validate_dsn_discount(work_group, data):
    if (work_group or "").strip().upper() != "DSN":
        return None
    dtype = "amount" if str(data.get("discount_type", "pct") or "").strip().lower() == "amount" else "pct"
    try:
        dval = float(data.get("discount_value", 0) or 0)
    except (TypeError, ValueError):
        return "ส่วนลดต้องเป็นตัวเลข"
    if dval < 0:
        return "ส่วนลดต้องไม่ติดลบ"
    if dtype == "pct" and dval > 100:
        return "ส่วนลด (%) ต้องอยู่ระหว่าง 0 ถึง 100"
    return None


def _recalc_and_save_boq(
    conn, work_order_id, boq_items, manual_est=None, work_group=None,
    manual_raw_value=None, discount_type="pct", discount_value=0.0
):
    cur = conn.cursor()
    cur.execute("DELETE FROM ro_boq_items WHERE work_order_id = ?", (work_order_id,))
    wg_upper = (work_group or "").strip().upper()
    default_fac = 0.60 if wg_upper == "DSN" else 1.0
    raw_total = 0.0
    total_est = 0.0
    for item in boq_items:
        qty = float(item.get("quantity", 0) or 0)
        up = float(item.get("unit_price", 0) or 0)
        fac = float(item.get("inhouse_factor") if item.get("inhouse_factor") is not None else default_fac)
        bf = float(item.get("base_fee", 0) or 0)
        ct = item.get("calc_type") or "standard"
        raw_total += calculate_boq_item_raw(qty, up, bf, ct)
        tot = calculate_boq_item_total(qty, up, fac, bf, ct)
        total_est += tot
        cur.execute("""
            INSERT INTO ro_boq_items (work_order_id, unit_rate_id, item_name, quantity, unit, unit_price, inhouse_factor, base_fee, calc_type, total_amount)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            work_order_id,
            item.get("unit_rate_id"),
            item.get("item_name", "รายการงาน"),
            qty,
            item.get("unit", ""),
            up,
            fac,
            bf,
            ct,
            tot,
        ))
    if boq_items:
        raw_before_discount = round(raw_total, 2)
        ih_before_discount = round(total_est, 2)
    elif manual_raw_value is not None and str(manual_raw_value).strip() != "":
        raw_before_discount = round(float(manual_raw_value or 0), 2)
        ih_before_discount = round(raw_before_discount * (0.60 if wg_upper == "DSN" else 1.0), 2)
    else:
        ih_before_discount = round(float(manual_est or 0), 2)
        raw_before_discount = round(ih_before_discount / 0.60, 2) if wg_upper == "DSN" else ih_before_discount

    final_est, _, norm_d_type, norm_d_val = apply_dsn_discount(
        ih_before_discount, wg_upper, discount_type, discount_value
    )
    cur.execute("""
        UPDATE work_orders
        SET estimated_value = ?, raw_estimated_value = ?, discount_type = ?, discount_value = ?
        WHERE id = ?
    """, (final_est, raw_before_discount, norm_d_type, norm_d_val, work_order_id))
    return final_est


def _save_committee_members(conn, order_id, members_list):
    """Replace all members of a committee order with normalized order and full names."""
    cur = conn.cursor()
    cur.execute("DELETE FROM committee_members WHERE committee_order_id = ?", (order_id,))
    idx = 0
    for m in members_list or []:
        pfx = str(m.get("prefix") or "").strip()
        fname = str(m.get("first_name") or "").strip()
        lname = str(m.get("last_name") or "").strip()
        full_nm = compose_member_full_name(pfx, fname, lname, m.get("full_name") or "")
        if not full_nm:
            continue
        idx += 1
        cid_raw = m.get("contact_id")
        contact_id = int(cid_raw) if cid_raw not in (None, "", 0, "0") else None
        if contact_id is not None:
            exists = cur.execute("SELECT id FROM contacts WHERE id = ?", (contact_id,)).fetchone()
            if not exists:
                contact_id = None
        cur.execute("""
            INSERT INTO committee_members (
                committee_order_id, contact_id, sort_order, prefix, first_name, last_name,
                full_name, position_text, agency_text, role, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            order_id,
            contact_id,
            idx,
            pfx,
            fname,
            lname,
            full_nm,
            str(m.get("position_text") or "").strip(),
            str(m.get("agency_text") or "").strip(),
            str(m.get("role") or "กรรมการ").strip() or "กรรมการ",
            str(m.get("note") or "").strip(),
        ))


def _clone_committee_order(conn, src_order_id, target_project_id, overrides=None):
    """Clone an existing committee_order and its snapshot members into target_project_id."""
    src = get_committee_order_detail(conn, src_order_id)
    if not src:
        return None
    ov = overrides or {}
    eff_period = max(1, int(ov.get("effective_from_period") or src.get("effective_from_period") or 1))
    order_no = str(ov["order_no"]).strip() if "order_no" in ov and ov["order_no"] is not None else src["order_no"]
    order_title = str(ov["order_title"]).strip() if "order_title" in ov and ov["order_title"] is not None else (
        src["order_title"] or f"คัดลอกจาก {src['project_code']}"
    )
    order_date = str(ov["order_date"]).strip() if "order_date" in ov and ov["order_date"] is not None else src["order_date"]
    note = str(ov["note"]).strip() if "note" in ov and ov["note"] is not None else src["note"]
    is_active = int(ov.get("is_active", 1))

    cur = conn.cursor()
    cur.execute("""
        INSERT INTO committee_orders (
            project_id, order_no, order_date, order_title, order_subject,
            duties, signer_name, signer_position, effective_from_period, is_active, note
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        target_project_id,
        order_no,
        order_date,
        order_title,
        src.get("order_subject", ""),
        src.get("duties", ""),
        src.get("signer_name", ""),
        src.get("signer_position", ""),
        eff_period,
        1 if is_active else 0,
        note,
    ))
    new_id = cur.lastrowid
    _save_committee_members(conn, new_id, src.get("members", []))
    return new_id


FAVICON_SVG = (
    b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">'
    b'<rect width="64" height="64" rx="14" fill="#1e3a8a"/>'
    b'<text x="32" y="42" text-anchor="middle" font-family="Segoe UI,Arial,sans-serif" '
    b'font-size="28" font-weight="800" fill="#fff">IH</text>'
    b'</svg>'
)

_CLIENT_DISCONNECT_ERRORS = (ConnectionResetError, ConnectionAbortedError, BrokenPipeError, TimeoutError)


def _disable_windows_quickedit():
    """Clear QuickEdit Mode on Windows consoles so clicking inside the window does not freeze the server."""
    if os.name != "nt":
        return
    try:
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-10)
        mode = ctypes.c_uint32()
        if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            new_mode = (mode.value & ~0x0040) | 0x0080
            kernel32.SetConsoleMode(handle, new_mode)
    except Exception:
        pass


class RobustThreadingHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True

    def handle_error(self, request, client_address):
        _, exc, _ = sys.exc_info()
        if isinstance(exc, _CLIENT_DISCONNECT_ERRORS):
            return
        super().handle_error(request, client_address)


class AppHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    timeout = 30

    def log_message(self, format, *args):
        pass

    def handle(self):
        self._response_started = False
        try:
            super().handle()
        except _CLIENT_DISCONNECT_ERRORS:
            self.close_connection = True

    def handle_one_request(self):
        self._response_started = False
        try:
            super().handle_one_request()
        except _CLIENT_DISCONNECT_ERRORS:
            self.close_connection = True

    def _send_raw(self, status, content_type, body, extra_headers=None, send_body=True):
        self._response_started = True
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        if send_body and body:
            try:
                self.wfile.write(body)
            except _CLIENT_DISCONNECT_ERRORS:
                self.close_connection = True

    def _send_json(self, status, data, send_body=True):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self._send_raw(
            status,
            "application/json; charset=utf-8",
            body,
            extra_headers={"Cache-Control": "no-store"},
            send_body=send_body,
        )

    def _handle_api_exception(self, exc):
        if isinstance(exc, _CLIENT_DISCONNECT_ERRORS):
            self.close_connection = True
            return
        if getattr(self, "_response_started", False):
            self.close_connection = True
            return
        return self._send_json(500, {"error": str(exc)})

    def _send_file_bytes(self, data_bytes, filename, content_type):
        encoded_fn = urllib.parse.quote(filename, safe="")
        self._send_raw(
            200,
            content_type,
            data_bytes,
            extra_headers={"Content-Disposition": f"attachment; filename=\"report\"; filename*=UTF-8''{encoded_fn}"},
        )

    def _serve_static(self, rel_path, head_only=False):
        if rel_path in ("", "/"):
            rel_path = "index.html"
        rel_path = rel_path.lstrip("/")
        full_path = os.path.abspath(os.path.join(STATIC_DIR, rel_path))
        if rel_path == "favicon.ico" and not os.path.isfile(full_path):
            self._send_raw(
                200,
                "image/svg+xml",
                FAVICON_SVG,
                extra_headers={"Cache-Control": "no-cache, must-revalidate"},
                send_body=not head_only,
            )
            return
        if not full_path.startswith(os.path.abspath(STATIC_DIR)) or not os.path.isfile(full_path):
            self._send_json(404, {"error": "Not found"}, send_body=not head_only)
            return
        ctype, _ = mimetypes.guess_type(full_path)
        if full_path.endswith(".js"):
            ctype = "application/javascript; charset=utf-8"
        elif full_path.endswith(".css"):
            ctype = "text/css; charset=utf-8"
        elif full_path.endswith(".html"):
            ctype = "text/html; charset=utf-8"
        with open(full_path, "rb") as f:
            raw = f.read()
        self._send_raw(
            200,
            ctype or "application/octet-stream",
            raw,
            extra_headers={"Cache-Control": "no-cache, must-revalidate"},
            send_body=not head_only,
        )

    def do_HEAD(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        if path == "/api/health":
            return self._send_json(200, {"ok": True, "service": "numap-inhouse"}, send_body=False)
        if not path.startswith("/api/"):
            return self._serve_static(path, head_only=True)
        return self._send_raw(200, "application/json; charset=utf-8", b"", send_body=False)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        if path == "/api/health":
            return self._send_json(200, {"ok": True, "service": "numap-inhouse"})

        if not path.startswith("/api/"):
            return self._serve_static(path)

        conn = get_conn()
        try:
            # GET /api/projects
            if path == "/api/projects":
                projs = [dict(r) for r in conn.execute("SELECT * FROM projects ORDER BY is_active DESC, id ASC").fetchall()]
                for pr in projs:
                    pr["periods"] = [dict(p) for p in conn.execute("SELECT * FROM periods WHERE project_id = ? ORDER BY period_no ASC", (pr["id"],)).fetchall()]
                return self._send_json(200, {"projects": projs})

            # GET /api/projects/<id>/dashboard
            m = re.match(r"^/api/projects/(\d+)/dashboard$", path)
            if m:
                proj_id = int(m.group(1))
                proj = conn.execute("SELECT * FROM projects WHERE id = ?", (proj_id,)).fetchone()
                if not proj:
                    return self._send_json(404, {"error": "Project not found"})
                last_p = conn.execute("SELECT id FROM periods WHERE project_id = ? ORDER BY period_no DESC LIMIT 1", (proj_id,)).fetchone()
                # Use highest period with claims, or period 1
                p_with_claims = conn.execute("""
                    SELECT p.id, p.period_no
                    FROM periods p
                    LEFT JOIN period_claims pc ON pc.period_id = p.id
                    WHERE p.project_id = ?
                    GROUP BY p.id
                    HAVING COUNT(pc.id) > 0
                    ORDER BY p.period_no DESC LIMIT 1
                """, (proj_id,)).fetchone()
                ref_pid = p_with_claims["id"] if p_with_claims else (
                    conn.execute("SELECT id FROM periods WHERE project_id = ? ORDER BY period_no ASC LIMIT 1", (proj_id,)).fetchone()["id"]
                )
                ctx = get_period_context(conn, ref_pid)
                total_wos = conn.execute("SELECT COUNT(*) FROM work_orders WHERE project_id = ?", (proj_id,)).fetchone()[0]
                done_wos = conn.execute("SELECT COUNT(*) FROM work_orders WHERE project_id = ? AND actual_pct >= 99.99", (proj_id,)).fetchone()[0]
                return self._send_json(200, {
                    "project": dict(proj),
                    "latest_active_period": ctx["period"],
                    "period_summaries": ctx["period_summaries"],
                    "table_4_1": ctx["table_4_1"],
                    "total_work_orders": total_wos,
                    "completed_work_orders": done_wos,
                    "unfinished_count": total_wos - done_wos,
                })

            # GET /api/projects/<id>/work-orders
            m = re.match(r"^/api/projects/(\d+)/work-orders$", path)
            if m:
                proj_id = int(m.group(1))
                period_id_str = (qs.get("period_id", [""])[0] or "").strip()
                ref_pno = None
                if period_id_str.isdigit():
                    p_row = conn.execute(
                        "SELECT period_no FROM periods WHERE id = ? AND project_id = ?",
                        (int(period_id_str), proj_id),
                    ).fetchone()
                    if p_row:
                        ref_pno = int(p_row["period_no"])

                wos = [dict(r) for r in conn.execute("SELECT * FROM work_orders WHERE project_id = ? ORDER BY ro_number DESC", (proj_id,)).fetchall()]
                boqs = conn.execute("""
                    SELECT b.* FROM ro_boq_items b
                    JOIN work_orders w ON w.id = b.work_order_id
                    WHERE w.project_id = ?
                    ORDER BY b.id ASC
                """, (proj_id,)).fetchall()
                boq_map = {}
                for b in boqs:
                    boq_map.setdefault(b["work_order_id"], []).append(dict(b))
                claims = conn.execute("""
                    SELECT pc.work_order_id, SUM(pc.claimed_pct) as sum_pct, SUM(pc.claimed_value) as sum_val
                    FROM period_claims pc
                    JOIN periods p ON p.id = pc.period_id
                    WHERE p.project_id = ?
                    GROUP BY pc.work_order_id
                """, (proj_id,)).fetchall()
                cmap = {c["work_order_id"]: dict(c) for c in claims}

                prev_claimed_map = {}
                if ref_pno is not None:
                    prev_rows = conn.execute("""
                        SELECT pc.work_order_id, COALESCE(SUM(pc.claimed_pct), 0) AS prev_pct
                        FROM period_claims pc
                        JOIN periods p ON p.id = pc.period_id
                        WHERE p.project_id = ? AND p.period_no < ?
                        GROUP BY pc.work_order_id
                    """, (proj_id, ref_pno)).fetchall()
                    prev_claimed_map = {r["work_order_id"]: min(100.0, round(float(r["prev_pct"] or 0), 2)) for r in prev_rows}

                for w in wos:
                    w["boq_items"] = boq_map.get(w["id"], [])
                    w["ro_code"] = f"RO.{w['work_group']}-{w['ro_number']:03d}"
                    c_info = cmap.get(w["id"], {})
                    w["total_claimed_pct"] = round(float(c_info.get("sum_pct") or 0), 2)
                    w["total_claimed_value"] = round(float(c_info.get("sum_val") or 0), 2)
                    prev_pct = prev_claimed_map.get(w["id"], 0.0) if ref_pno is not None else 0.0
                    if ref_pno is not None:
                        if prev_pct > 0:
                            min_pct = prev_pct
                        elif int(w["created_period_no"] or 1) < ref_pno and 0 < float(w["actual_pct"] or 0) < 100:
                            min_pct = round(float(w["actual_pct"]), 2)
                        else:
                            min_pct = 0.0
                    else:
                        min_pct = 0.0
                    w["prev_claimed_pct"] = prev_pct
                    w["min_actual_pct"] = min_pct
                return self._send_json(200, {"work_orders": wos})

            # GET /api/work-orders/copy-sources
            if path == "/api/work-orders/copy-sources":
                proj_id_str = (qs.get("project_id", [""])[0] or "").strip()
                pref_pid = int(proj_id_str) if proj_id_str.isdigit() else 0
                rows = conn.execute("""
                    SELECT w.id, w.project_id, p.code AS project_code, w.ro_number, w.work_group,
                           w.title, w.project_name, w.description
                    FROM work_orders w
                    JOIN projects p ON p.id = w.project_id
                    ORDER BY (CASE WHEN w.project_id = ? THEN 0 ELSE 1 END) ASC, w.project_id DESC, w.ro_number DESC
                """, (pref_pid,)).fetchall()
                sources = []
                for r in rows:
                    d = dict(r)
                    d["ro_code"] = f"RO.{d['work_group']}-{d['ro_number']:03d}"
                    sources.append(d)
                return self._send_json(200, {"sources": sources})

            # GET /api/work-orders/<id>
            m = re.match(r"^/api/work-orders/(\d+)$", path)
            if m:
                wo_id = int(m.group(1))
                w_row = conn.execute("SELECT * FROM work_orders WHERE id = ?", (wo_id,)).fetchone()
                if not w_row:
                    return self._send_json(404, {"error": "Work order not found"})
                wo = dict(w_row)
                wo["ro_code"] = f"RO.{wo['work_group']}-{wo['ro_number']:03d}"
                wo["boq_items"] = [dict(b) for b in conn.execute(
                    "SELECT * FROM ro_boq_items WHERE work_order_id = ? ORDER BY id ASC", (wo_id,)
                ).fetchall()]
                return self._send_json(200, {"work_order": wo})

            # GET /api/periods/<id>/simulator
            m = re.match(r"^/api/periods/(\d+)/simulator$", path)
            if m:
                period_id = int(m.group(1))
                ctx = get_period_context(conn, period_id)
                return self._send_json(200, {
                    "project": ctx["project"],
                    "period": ctx["period"],
                    "simulator_items": ctx["simulator_items"],
                    "table_4_1": ctx["table_4_1"],
                    "table_4_2": ctx["table_4_2"],
                    "date_range_long": ctx["date_range_long"],
                    "date_range_short": ctx["date_range_short"],
                })

            # GET /api/periods/<id>/report-preview
            m = re.match(r"^/api/periods/(\d+)/report-preview$", path)
            if m:
                period_id = int(m.group(1))
                ctx = get_period_context(conn, period_id)
                return self._send_json(200, {
                    "project": ctx["project"],
                    "period": ctx["period"],
                    "date_range_long": ctx["date_range_long"],
                    "date_range_short": ctx["date_range_short"],
                    "table_2_1": ctx["table_2_1"],
                    "table_2_2": ctx["table_2_2"],
                    "ro_by_group": ctx["ro_by_group"],
                    "unfinished_end": ctx["unfinished_end"],
                    "table_4_1": ctx["table_4_1"],
                    "table_4_2": ctx["table_4_2"],
                    "committee": ctx["committee"],
                })

            # GET /api/periods/<id>/export-zip
            m = re.match(r"^/api/periods/(\d+)/export-zip$", path)
            if m:
                period_id = int(m.group(1))
                ctx = get_period_context(conn, period_id)
                w_files = generate_all_word_reports(ctx)
                e_files = generate_all_excel_reports(ctx)
                buf = io.BytesIO()
                with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for fname, b in w_files.items():
                        zf.writestr(f"Word/{fname}", b)
                    for fname, b in e_files.items():
                        zf.writestr(f"Excel/{fname}", b)
                zip_name = f"รายงานประจำเดือน_{ctx['project']['code']}_งวดที่_{ctx['period']['period_no']}.zip"
                return self._send_file_bytes(buf.getvalue(), zip_name, "application/zip")

            # GET /api/periods/<id>/export-file?type=...
            m = re.match(r"^/api/periods/(\d+)/export-file$", path)
            if m:
                period_id = int(m.group(1))
                ftype = (qs.get("type", [""])[0] or "").strip()
                ctx = get_period_context(conn, period_id)
                pno = ctx["period"]["period_no"]
                code = ctx["project"]["code"]
                docx_ctype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                xlsx_ctype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                generators = {
                    "toc": (f"สารบัญ_{code}-งวด{pno}.docx", docx_ctype, generate_toc_docx),
                    "committee": (f"รายชื่อคณะกรรมการตรวจรับ_{code}-งวด{pno}.docx", docx_ctype, generate_committee_docx),
                    "ch2_tables": (f"บทที่2_ตารางรายละเอียดงาน_{code}-งวด{pno}.docx", docx_ctype, generate_ch2_tables_docx),
                    "ch2_samples": (f"บทที่2_ตัวอย่างงาน_{code}-งวด{pno}.docx", docx_ctype, generate_ch2_samples_docx),
                    "ch3": (f"บทที่3_งานงวดถัดไป_{code}-งวด{pno}.docx", docx_ctype, generate_ch3_docx),
                    "ch4": (f"บทที่4_สรุปมูลค่าผลงาน_{code}-งวด{pno}.docx", docx_ctype, generate_ch4_docx),
                    "excel_summary": (f"สรุปตาราง_Report_{code}-งวด{pno}.xlsx", xlsx_ctype, generate_summary_report_excel),
                    "excel_ro": (f"รายการใบสั่งงาน_{code}-งวด{pno}.xlsx", xlsx_ctype, generate_ro_master_excel),
                    "excel_val": (f"สรุปมูลค่างาน_{code}-งวด{pno}.xlsx", xlsx_ctype, generate_valuation_excel),
                    "excel_schedule": (f"แผนภูมิสรุปแผนงาน_3-{pno}_{code}.xlsx", xlsx_ctype, generate_schedule_excel),
                }
                if ftype not in generators:
                    return self._send_json(400, {"error": f"Unknown export type: {ftype}"})
                fname, ctype, fn = generators[ftype]
                return self._send_file_bytes(fn(ctx), fname, ctype)

            # GET /api/unit-rates
            if path == "/api/unit-rates":
                rates = [dict(r) for r in conn.execute("SELECT * FROM unit_rates ORDER BY sort_order ASC, id ASC").fetchall()]
                return self._send_json(200, {"unit_rates": rates})

            # GET /api/assignees
            if path == "/api/assignees":
                assignees = [dict(r) for r in conn.execute("SELECT * FROM assignees ORDER BY sort_order ASC, name ASC, id ASC").fetchall()]
                return self._send_json(200, {"assignees": assignees})

            # GET /api/work-titles
            if path == "/api/work-titles":
                titles = [dict(r) for r in conn.execute("SELECT * FROM work_titles ORDER BY sort_order ASC, title ASC, id ASC").fetchall()]
                return self._send_json(200, {"work_titles": titles})

            # GET /api/contacts
            if path == "/api/contacts":
                contacts = [dict(r) for r in conn.execute("""
                    SELECT c.*, (SELECT COUNT(*) FROM contact_history ch WHERE ch.contact_id = c.id) AS history_count
                    FROM contacts c ORDER BY c.id ASC
                """).fetchall()]
                return self._send_json(200, {"contacts": contacts})

            # GET /api/contacts/<id>/history
            m = re.match(r"^/api/contacts/(\d+)/history$", path)
            if m:
                cid = int(m.group(1))
                c_row = conn.execute("SELECT * FROM contacts WHERE id = ?", (cid,)).fetchone()
                if not c_row:
                    return self._send_json(404, {"error": "Contact not found"})
                hist = [dict(r) for r in conn.execute(
                    "SELECT * FROM contact_history WHERE contact_id = ? ORDER BY id DESC",
                    (cid,),
                ).fetchall()]
                return self._send_json(200, {"contact": dict(c_row), "history": hist})

            # GET /api/projects/<id>/committees
            m = re.match(r"^/api/projects/(\d+)/committees$", path)
            if m:
                proj_id = int(m.group(1))
                rows = conn.execute("""
                    SELECT id FROM committee_orders
                    WHERE project_id = ?
                    ORDER BY effective_from_period ASC, id ASC
                """, (proj_id,)).fetchall()
                committees = [get_committee_order_detail(conn, r["id"]) for r in rows]
                return self._send_json(200, {"committees": [c for c in committees if c]})

            # GET /api/committees/copy-sources
            if path == "/api/committees/copy-sources":
                proj_id_str = (qs.get("project_id", [""])[0] or "").strip()
                pref_pid = int(proj_id_str) if proj_id_str.isdigit() else 0
                rows = conn.execute("""
                    SELECT co.id, co.project_id, p.code AS project_code, p.name AS project_name,
                           co.order_no, co.order_title, co.order_date, co.effective_from_period, co.is_active,
                           (SELECT COUNT(*) FROM committee_members cm WHERE cm.committee_order_id = co.id) AS member_count
                    FROM committee_orders co
                    JOIN projects p ON p.id = co.project_id
                    ORDER BY (CASE WHEN co.project_id = ? THEN 0 ELSE 1 END) ASC,
                             co.project_id DESC, co.effective_from_period DESC, co.id DESC
                """, (pref_pid,)).fetchall()
                return self._send_json(200, {"sources": [dict(r) for r in rows]})

            # GET /api/committees/<id>
            m = re.match(r"^/api/committees/(\d+)$", path)
            if m:
                oid = int(m.group(1))
                detail = get_committee_order_detail(conn, oid)
                if not detail:
                    return self._send_json(404, {"error": "Committee order not found"})
                return self._send_json(200, {"committee": detail})

            return self._send_json(404, {"error": "API endpoint not found"})
        except Exception as e:
            return self._handle_api_exception(e)
        finally:
            conn.close()

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        conn = get_conn()
        try:
            data = _parse_json_body(self)

            # POST /api/projects
            if path == "/api/projects":
                cur = conn.cursor()
                cval = float(data.get("contract_value", 25698029.50) or 25698029.50)
                tp = int(data.get("total_periods", 11) or 11)
                mb = float(data.get("monthly_billing") or round(cval / tp, 2))
                mt = float(data.get("monthly_target") or round(mb * 1.2, 2))
                cur.execute("""
                    INSERT INTO projects (code, name, contract_value, monthly_billing, monthly_target, total_periods, is_active)
                    VALUES (?, ?, ?, ?, ?, ?, 0)
                """, (data["code"].strip(), data["name"].strip(), cval, mb, mt, tp))
                pid = cur.lastrowid
                for pno in range(1, tp + 1):
                    cur.execute("""
                        INSERT INTO periods (project_id, period_no, month_label, date_range_text, start_date, end_date, contract_amount, target_amount, status)
                        VALUES (?, ?, ?, ?, '', '', ?, ?, 'draft')
                    """, (pid, pno, f"งวด {pno}", f"งวดที่ {pno}", mb, mt))
                copy_cm_raw = data.get("copy_committee_from_id")
                if copy_cm_raw not in (None, "", 0, "0"):
                    _clone_committee_order(conn, int(copy_cm_raw), pid, {"effective_from_period": 1})
                conn.commit()
                return self._send_json(200, {"id": pid})

            # POST /api/projects/<id>/activate
            m = re.match(r"^/api/projects/(\d+)/activate$", path)
            if m:
                proj_id = int(m.group(1))
                conn.execute("UPDATE projects SET is_active = 0")
                conn.execute("UPDATE projects SET is_active = 1 WHERE id = ?", (proj_id,))
                conn.commit()
                return self._send_json(200, {"ok": True})

            # PUT /api/work-titles/<id>
            m = re.match(r"^/api/work-titles/(\d+)$", path)
            if m:
                t_id = int(m.group(1))
                cur = conn.cursor()
                old_row = cur.execute("SELECT * FROM work_titles WHERE id = ?", (t_id,)).fetchone()
                if not old_row:
                    return self._send_json(404, {"error": "Work title not found"})
                title_txt = (data.get("title") or "").strip()
                if not title_txt:
                    return self._send_json(400, {"error": "กรุณาระบุชื่อเรื่อง"})
                dup = cur.execute("SELECT id FROM work_titles WHERE TRIM(title) = ? AND id != ?", (title_txt, t_id)).fetchone()
                if dup:
                    return self._send_json(400, {"error": "มีชื่อเรื่องนี้อยู่แล้ว"})
                wg = (data.get("work_group") or "").strip().upper()
                note = (data.get("note") or "").strip()
                cur.execute(
                    "UPDATE work_titles SET title = ?, work_group = ?, note = ? WHERE id = ?",
                    (title_txt, wg, note, t_id),
                )
                if old_row["title"].strip() != title_txt:
                    cur.execute(
                        "UPDATE work_orders SET title = ? WHERE TRIM(title) = TRIM(?)",
                        (title_txt, old_row["title"]),
                    )
                conn.commit()
                return self._send_json(200, {"ok": True})

            # POST /api/projects/<id>/renumber-ros
            m = re.match(r"^/api/projects/(\d+)/renumber-ros$", path)
            if m:
                proj_id = int(m.group(1))
                cur = conn.cursor()
                rows = cur.execute("""
                    SELECT id FROM work_orders
                    WHERE project_id = ?
                    ORDER BY CASE WHEN TRIM(request_date) = '' THEN '9999-99-99' ELSE request_date END ASC,
                             ro_number ASC, id ASC
                """, (proj_id,)).fetchall()
                for idx, r in enumerate(rows):
                    cur.execute("UPDATE work_orders SET ro_number = ? WHERE id = ?", (-r["id"] - 1000000, r["id"]))
                for idx, r in enumerate(rows, start=1):
                    cur.execute("UPDATE work_orders SET ro_number = ? WHERE id = ?", (idx, r["id"]))
                conn.commit()
                return self._send_json(200, {"ok": True, "renumbered": len(rows)})

            # POST /api/work-orders
            if path == "/api/work-orders":
                proj_id = int(data["project_id"])
                wg = str(data["work_group"]).strip().upper()
                disc_err = _validate_dsn_discount(wg, data)
                if disc_err:
                    return self._send_json(400, {"error": disc_err})
                if "ro_number" in data and data["ro_number"]:
                    ro_no = int(data["ro_number"])
                else:
                    mx = conn.execute("SELECT COALESCE(MAX(ro_number), 0) FROM work_orders WHERE project_id = ?", (proj_id,)).fetchone()[0]
                    ro_no = int(mx) + 1
                ag = normalize_agency(data.get("agency_code", "สวก."))
                act_pct = float(data.get("actual_pct", 0) or 0)
                contact_name = data.get("contact_name", "").strip()
                sub_agency = data.get("sub_agency", "").strip()
                contact_added, _, contact_pos = _ensure_contact_exists(conn, contact_name, ag, sub_agency)
                cur = conn.cursor()
                # Check if requested ro_no collides; if so insert at temp negative and renumber safely
                conflict = cur.execute(
                    "SELECT id FROM work_orders WHERE project_id = ? AND ro_number = ?",
                    (proj_id, ro_no),
                ).fetchone()
                mx_id = cur.execute("SELECT COALESCE(MAX(id), 0) + 1 FROM work_orders").fetchone()[0]
                insert_ro_no = (-1000000 - int(mx_id)) if conflict else ro_no
                cur.execute("""
                    INSERT INTO work_orders (
                        project_id, ro_number, work_group, title, project_name, description,
                        request_date, contact_name, agency_code, sub_agency, assign_to,
                        complete_date, actual_pct, estimated_value, result_summary, contact_position, created_period_no
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    proj_id, insert_ro_no, wg,
                    data.get("title", "").strip(),
                    data.get("project_name", "").strip(),
                    data.get("description", "").strip(),
                    data.get("request_date", ""),
                    contact_name,
                    ag,
                    sub_agency,
                    join_assignees(data.get("assign_to", "")),
                    data.get("complete_date", ""),
                    act_pct,
                    float(data.get("estimated_value", 0) or 0),
                    data.get("result_summary", "").strip(),
                    contact_pos,
                    int(data.get("created_period_no", 1) or 1),
                ))
                wo_id = cur.lastrowid
                if conflict:
                    _update_ro_number_safely(conn, proj_id, wo_id, ro_no)
                final_est = _recalc_and_save_boq(
                    conn, wo_id, data.get("boq_items", []), data.get("estimated_value", 0),
                    work_group=wg, manual_raw_value=data.get("manual_raw_value"),
                    discount_type=data.get("discount_type", "pct"),
                    discount_value=data.get("discount_value", 0),
                )
                # Optionally initialize claim in created_period_no
                pno = int(data.get("created_period_no", 1) or 1)
                p_row = conn.execute("SELECT id FROM periods WHERE project_id = ? AND period_no = ?", (proj_id, pno)).fetchone()
                if p_row:
                    init_claim_pct = min(100.0, max(0.0, float(data.get("initial_claim_pct", act_pct) or 0)))
                    init_val = round(final_est * (init_claim_pct / 100.0), 2)
                    cur.execute("""
                        INSERT OR REPLACE INTO period_claims (period_id, work_order_id, claimed_pct, claimed_value, is_deferred, note)
                        VALUES (?, ?, ?, ?, 0, '')
                    """, (p_row["id"], wo_id, init_claim_pct, init_val))
                conn.commit()
                return self._send_json(200, {"id": wo_id, "ro_number": ro_no, "estimated_value": final_est, "contact_added": contact_added})

            # POST /api/periods/<id>/claims
            m = re.match(r"^/api/periods/(\d+)/claims$", path)
            if m:
                period_id = int(m.group(1))
                p_row = conn.execute("SELECT * FROM periods WHERE id = ?", (period_id,)).fetchone()
                if not p_row:
                    return self._send_json(404, {"error": "Period not found"})
                if p_row["status"] == "locked" and not data.get("force"):
                    return self._send_json(400, {"error": "งวดนี้ถูกล็อกแล้ว กรุณาปลดล็อกก่อนแก้ไข"})

                claims_list = data.get("claims", [])
                cur = conn.cursor()
                for c in claims_list:
                    wo_id = int(c["work_order_id"])
                    wo = cur.execute("SELECT estimated_value FROM work_orders WHERE id = ?", (wo_id,)).fetchone()
                    est = float(wo["estimated_value"] or 0) if wo else 0.0
                    is_def = 1 if c.get("is_deferred") else 0
                    cpct = 0.0 if is_def else max(0.0, min(100.0, round(float(c.get("claimed_pct", 0) or 0), 2)))
                    # Optional direct claimed_value override if provided and exact
                    if "claimed_value" in c and c["claimed_value"] is not None and not is_def and abs(float(c["claimed_value"]) - est * cpct / 100.0) < 1.0:
                        cval = round(float(c["claimed_value"]), 2)
                    else:
                        cval = 0.0 if is_def else round(est * (cpct / 100.0), 2)
                    cur.execute("""
                        INSERT INTO period_claims (period_id, work_order_id, claimed_pct, claimed_value, is_deferred, note)
                        VALUES (?, ?, ?, ?, ?, ?)
                        ON CONFLICT(period_id, work_order_id) DO UPDATE SET
                            claimed_pct = excluded.claimed_pct,
                            claimed_value = excluded.claimed_value,
                            is_deferred = excluded.is_deferred,
                            note = excluded.note
                    """, (period_id, wo_id, cpct, cval, is_def, str(c.get("note", "") or "")))
                conn.commit()
                ctx = get_period_context(conn, period_id)
                return self._send_json(200, {
                    "ok": True,
                    "table_4_1": ctx["table_4_1"],
                    "simulator_items": ctx["simulator_items"],
                })

            # POST /api/periods/<id>/auto-balance
            m = re.match(r"^/api/periods/(\d+)/auto-balance$", path)
            if m:
                period_id = int(m.group(1))
                ctx = get_period_context(conn, period_id)
                target = float(data.get("target_amount") or ctx["period"]["target_amount"])
                res = _auto_balance_items(ctx, target)
                if data.get("apply"):
                    cur = conn.cursor()
                    for item in res["items"]:
                        cur.execute("""
                            INSERT INTO period_claims (period_id, work_order_id, claimed_pct, claimed_value, is_deferred, note)
                            VALUES (?, ?, ?, ?, ?, ?)
                            ON CONFLICT(period_id, work_order_id) DO UPDATE SET
                                claimed_pct = excluded.claimed_pct,
                                claimed_value = excluded.claimed_value,
                                is_deferred = excluded.is_deferred
                        """, (period_id, item["work_order_id"], item["claimed_pct"], item["claimed_value"], item["is_deferred"], item["note"]))
                    conn.commit()
                return self._send_json(200, res)

            # POST /api/periods/<id>/toggle-lock
            m = re.match(r"^/api/periods/(\d+)/toggle-lock$", path)
            if m:
                period_id = int(m.group(1))
                p_row = conn.execute("SELECT status FROM periods WHERE id = ?", (period_id,)).fetchone()
                if not p_row:
                    return self._send_json(404, {"error": "Period not found"})
                new_status = "draft" if p_row["status"] == "locked" else "locked"
                conn.execute("UPDATE periods SET status = ? WHERE id = ?", (new_status, period_id))
                conn.commit()
                return self._send_json(200, {"status": new_status})

            # POST /api/unit-rates
            if path == "/api/unit-rates":
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO unit_rates (work_group, category, item_name, unit, unit_price, inhouse_factor, base_fee, calc_type, sort_order)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    data["work_group"].upper(),
                    data.get("category", "ทั่วไป"),
                    data["item_name"],
                    data.get("unit", "งาน"),
                    float(data.get("unit_price", 0) or 0),
                    float(data.get("inhouse_factor", 1.0) or 1.0),
                    float(data.get("base_fee", 0) or 0),
                    data.get("calc_type", "standard"),
                    int(data.get("sort_order", 100) or 100),
                ))
                conn.commit()
                return self._send_json(200, {"id": cur.lastrowid})

            # POST /api/assignees
            if path == "/api/assignees":
                name = (data.get("name") or "").strip()
                if not name:
                    return self._send_json(400, {"error": "กรุณาระบุชื่อผู้รับผิดชอบ"})
                if "," in name:
                    return self._send_json(400, {"error": "ชื่อผู้รับผิดชอบห้ามมีเครื่องหมายจุลภาค (,)"})
                cur = conn.cursor()
                dup = cur.execute("SELECT id FROM assignees WHERE TRIM(name) = ?", (name,)).fetchone()
                if dup:
                    return self._send_json(400, {"error": "มีชื่อผู้รับผิดชอบนี้อยู่แล้ว"})
                wg = (data.get("work_group") or "").strip().upper()
                note = (data.get("note") or "").strip()
                sort_order = int(data.get("sort_order", 100) or 100)
                cur.execute(
                    "INSERT INTO assignees (name, work_group, note, sort_order) VALUES (?, ?, ?, ?)",
                    (name, wg, note, sort_order),
                )
                conn.commit()
                return self._send_json(200, {"id": cur.lastrowid})

            # POST /api/work-titles
            if path == "/api/work-titles":
                title_txt = (data.get("title") or "").strip()
                if not title_txt:
                    return self._send_json(400, {"error": "กรุณาระบุชื่อเรื่อง"})
                cur = conn.cursor()
                dup = cur.execute("SELECT id FROM work_titles WHERE TRIM(title) = ?", (title_txt,)).fetchone()
                if dup:
                    return self._send_json(400, {"error": "มีชื่อเรื่องนี้อยู่แล้ว"})
                wg = (data.get("work_group") or "").strip().upper()
                note = (data.get("note") or "").strip()
                sort_order = int(data.get("sort_order", 100) or 100)
                cur.execute(
                    "INSERT INTO work_titles (title, work_group, note, sort_order) VALUES (?, ?, ?, ?)",
                    (title_txt, wg, note, sort_order),
                )
                conn.commit()
                return self._send_json(200, {"id": cur.lastrowid})

            # POST /api/contacts
            if path == "/api/contacts":
                ag = normalize_agency(data.get("agency_code", ""))
                disp = data.get("display_name") or f"คุณ{data.get('first_name', '')} {data.get('last_name', '')}".strip()
                sub_ag = data.get("sub_agency", "")
                pos = data.get("position", "")
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO contacts (prefix, first_name, last_name, display_name, agency_code, agency_full_name, sub_agency, position)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    data.get("prefix", ""),
                    data.get("first_name", ""),
                    data.get("last_name", ""),
                    disp,
                    ag,
                    data.get("agency_full_name") or get_agency_full_name(ag),
                    sub_ag,
                    pos,
                ))
                cid = cur.lastrowid
                _log_contact_history(conn, cid, ag, sub_ag, pos, data.get("effective_date", ""), data.get("note", "เพิ่มรายชื่อเริ่มต้น"))
                conn.commit()
                return self._send_json(200, {"id": cid})

            # POST /api/projects/<id>/committees
            m = re.match(r"^/api/projects/(\d+)/committees$", path)
            if m:
                proj_id = int(m.group(1))
                proj = conn.execute("SELECT id FROM projects WHERE id = ?", (proj_id,)).fetchone()
                if not proj:
                    return self._send_json(404, {"error": "Project not found"})
                order_no = str(data.get("order_no") or "").strip()
                order_title = str(data.get("order_title") or "").strip()
                if not order_no and not order_title:
                    return self._send_json(400, {"error": "กรุณาระบุเลขที่คำสั่งหรือชื่อชุดคำสั่ง"})
                eff_period = int(data.get("effective_from_period") or 1)
                if eff_period < 1:
                    return self._send_json(400, {"error": "งวดที่มีผลต้องตั้งแต่ 1 ขึ้นไป"})
                if not order_title:
                    order_title = f"ชุดคำสั่งงวดที่ {eff_period}"
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO committee_orders (
                        project_id, order_no, order_date, order_title, order_subject,
                        duties, signer_name, signer_position, effective_from_period, is_active, note
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    proj_id,
                    order_no,
                    str(data.get("order_date") or "").strip(),
                    order_title,
                    str(data.get("order_subject") or "").strip(),
                    str(data.get("duties") or "").strip(),
                    str(data.get("signer_name") or "").strip(),
                    str(data.get("signer_position") or "").strip(),
                    eff_period,
                    1 if int(data.get("is_active", 1)) else 0,
                    str(data.get("note") or "").strip(),
                ))
                oid = cur.lastrowid
                _save_committee_members(conn, oid, data.get("members", []))
                conn.commit()
                return self._send_json(200, {"id": oid, "committee": get_committee_order_detail(conn, oid)})

            # POST /api/committees/<id>/duplicate
            m = re.match(r"^/api/committees/(\d+)/duplicate$", path)
            if m:
                src_id = int(m.group(1))
                src = conn.execute("SELECT project_id FROM committee_orders WHERE id = ?", (src_id,)).fetchone()
                if not src:
                    return self._send_json(404, {"error": "Committee order not found"})
                target_pid = int(data.get("target_project_id") or src["project_id"])
                proj = conn.execute("SELECT id FROM projects WHERE id = ?", (target_pid,)).fetchone()
                if not proj:
                    return self._send_json(404, {"error": "Target project not found"})
                overrides = {}
                for k in ("effective_from_period", "order_no", "order_title", "order_date", "note", "is_active"):
                    if k in data and data[k] is not None and (k != "effective_from_period" or str(data[k]).strip() != ""):
                        overrides[k] = data[k]
                if "effective_from_period" in overrides and int(overrides["effective_from_period"]) < 1:
                    return self._send_json(400, {"error": "งวดที่มีผลต้องตั้งแต่ 1 ขึ้นไป"})
                new_id = _clone_committee_order(conn, src_id, target_pid, overrides)
                conn.commit()
                return self._send_json(200, {"id": new_id, "committee": get_committee_order_detail(conn, new_id)})

            return self._send_json(404, {"error": "POST endpoint not found"})
        except Exception as e:
            return self._handle_api_exception(e)
        finally:
            conn.close()

    def do_PUT(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        conn = get_conn()
        try:
            data = _parse_json_body(self)

            # PUT /api/work-orders/<id>
            m = re.match(r"^/api/work-orders/(\d+)$", path)
            if m:
                wo_id = int(m.group(1))
                cur = conn.cursor()
                wo_row = cur.execute(
                    "SELECT id, project_id, contact_position, created_period_no, actual_pct FROM work_orders WHERE id = ?",
                    (wo_id,),
                ).fetchone()
                if not wo_row:
                    return self._send_json(404, {"error": "Work order not found"})
                new_actual_pct = float(data.get("actual_pct", 0) or 0)
                if new_actual_pct < 0 or new_actual_pct > 100:
                    return self._send_json(400, {"error": "ความก้าวหน้าต้องอยู่ระหว่าง 0% ถึง 100%"})
                active_pno = data.get("active_period_no")
                if active_pno is not None and str(active_pno).strip() != "":
                    min_pct = _compute_min_actual_pct(conn, wo_row, int(active_pno))
                    if new_actual_pct < min_pct - 0.001:
                        return self._send_json(400, {"error": f"ความก้าวหน้าไม่สามารถน้อยกว่างวดก่อนหน้า ({min_pct:g}%) ได้"})
                ag = normalize_agency(data.get("agency_code", "สวก."))
                contact_name = data.get("contact_name", "").strip()
                sub_agency = data.get("sub_agency", "").strip()
                contact_added, _, contact_pos = _ensure_contact_exists(conn, contact_name, ag, sub_agency)
                keep_pos = wo_row["contact_position"] or contact_pos
                new_wg = str(data["work_group"]).strip().upper()
                disc_err = _validate_dsn_discount(new_wg, data)
                if disc_err:
                    return self._send_json(400, {"error": disc_err})
                new_ro_no = int(data["ro_number"])
                _update_ro_number_safely(conn, wo_row["project_id"], wo_id, new_ro_no)
                cur.execute("""
                    UPDATE work_orders SET
                        work_group = ?, title = ?, project_name = ?, description = ?,
                        request_date = ?, contact_name = ?, agency_code = ?, sub_agency = ?, assign_to = ?,
                        complete_date = ?, actual_pct = ?, result_summary = ?, contact_position = ?, created_period_no = ?
                    WHERE id = ?
                """, (
                    new_wg,
                    data.get("title", "").strip(),
                    data.get("project_name", "").strip(),
                    data.get("description", "").strip(),
                    data.get("request_date", ""),
                    contact_name,
                    ag,
                    sub_agency,
                    join_assignees(data.get("assign_to", "")),
                    data.get("complete_date", ""),
                    new_actual_pct,
                    data.get("result_summary", "").strip(),
                    keep_pos,
                    int(data.get("created_period_no", 1) or 1),
                    wo_id,
                ))
                final_est = _recalc_and_save_boq(
                    conn, wo_id, data.get("boq_items", []), data.get("estimated_value", 0),
                    work_group=new_wg, manual_raw_value=data.get("manual_raw_value"),
                    discount_type=data.get("discount_type", "pct"),
                    discount_value=data.get("discount_value", 0),
                )
                conn.commit()
                return self._send_json(200, {"ok": True, "estimated_value": final_est, "contact_added": contact_added})

            # PUT /api/contacts/<id>
            m = re.match(r"^/api/contacts/(\d+)$", path)
            if m:
                cid = int(m.group(1))
                cur = conn.cursor()
                old_c = cur.execute("SELECT * FROM contacts WHERE id = ?", (cid,)).fetchone()
                if not old_c:
                    return self._send_json(404, {"error": "Contact not found"})
                disp = (data.get("display_name") or old_c["display_name"]).strip()
                ag = normalize_agency(data.get("agency_code") or old_c["agency_code"])
                sub_ag = (data.get("sub_agency") or "").strip()
                pos = (data.get("position") or "").strip()
                eff_date = (data.get("effective_date") or "").strip()
                note = (data.get("note") or "").strip()

                changed = (
                    (old_c["agency_code"] or "") != ag
                    or (old_c["sub_agency"] or "") != sub_ag
                    or (old_c["position"] or "") != pos
                )
                if changed:
                    # Snapshot old position into historical work orders before overwriting contact's current position
                    if old_c["position"]:
                        cur.execute("""
                            UPDATE work_orders SET contact_position = ?
                            WHERE TRIM(contact_name) = TRIM(?) AND (contact_position IS NULL OR contact_position = '')
                        """, (old_c["position"], old_c["display_name"]))
                    has_hist = cur.execute("SELECT COUNT(*) FROM contact_history WHERE contact_id = ?", (cid,)).fetchone()[0]
                    if has_hist == 0:
                        _log_contact_history(
                            conn, cid, old_c["agency_code"], old_c["sub_agency"], old_c["position"],
                            "", "ตำแหน่ง/สังกัดเดิมก่อนปรับแก้"
                        )
                    _log_contact_history(
                        conn, cid, ag, sub_ag, pos, eff_date,
                        note or "อัปเดตตำแหน่ง/สังกัด"
                    )

                cur.execute("""
                    UPDATE contacts SET
                        display_name = ?, agency_code = ?, agency_full_name = ?, sub_agency = ?, position = ?
                    WHERE id = ?
                """, (disp, ag, get_agency_full_name(ag), sub_ag, pos, cid))
                conn.commit()
                return self._send_json(200, {"ok": True, "history_logged": changed})

            # PUT /api/unit-rates/<id>
            m = re.match(r"^/api/unit-rates/(\d+)$", path)
            if m:
                ur_id = int(m.group(1))
                conn.execute("""
                    UPDATE unit_rates SET
                        work_group = ?, category = ?, item_name = ?, unit = ?,
                        unit_price = ?, inhouse_factor = ?, base_fee = ?, calc_type = ?
                    WHERE id = ?
                """, (
                    data["work_group"].upper(),
                    data.get("category", "ทั่วไป"),
                    data["item_name"],
                    data.get("unit", "งาน"),
                    float(data.get("unit_price", 0) or 0),
                    float(data.get("inhouse_factor", 1.0) or 1.0),
                    float(data.get("base_fee", 0) or 0),
                    data.get("calc_type", "standard"),
                    ur_id,
                ))
                conn.commit()
                return self._send_json(200, {"ok": True})

            # PUT /api/assignees/<id>
            m = re.match(r"^/api/assignees/(\d+)$", path)
            if m:
                a_id = int(m.group(1))
                cur = conn.cursor()
                old_row = cur.execute("SELECT * FROM assignees WHERE id = ?", (a_id,)).fetchone()
                if not old_row:
                    return self._send_json(404, {"error": "Assignee not found"})
                name = (data.get("name") or "").strip()
                if not name:
                    return self._send_json(400, {"error": "กรุณาระบุชื่อผู้รับผิดชอบ"})
                if "," in name:
                    return self._send_json(400, {"error": "ชื่อผู้รับผิดชอบห้ามมีเครื่องหมายจุลภาค (,)"})
                dup = cur.execute("SELECT id FROM assignees WHERE TRIM(name) = ? AND id != ?", (name, a_id)).fetchone()
                if dup:
                    return self._send_json(400, {"error": "มีชื่อผู้รับผิดชอบนี้อยู่แล้ว"})
                wg = (data.get("work_group") or "").strip().upper()
                note = (data.get("note") or "").strip()
                cur.execute(
                    "UPDATE assignees SET name = ?, work_group = ?, note = ? WHERE id = ?",
                    (name, wg, note, a_id),
                )
                if old_row["name"].strip() != name:
                    old_nm = old_row["name"].strip()
                    wo_rows = cur.execute(
                        "SELECT id, assign_to FROM work_orders WHERE assign_to LIKE ?",
                        (f"%{old_nm}%",),
                    ).fetchall()
                    for wr in wo_rows:
                        parts = split_assignees(wr["assign_to"])
                        if old_nm in parts:
                            new_parts = [name if p == old_nm else p for p in parts]
                            cur.execute(
                                "UPDATE work_orders SET assign_to = ? WHERE id = ?",
                                (join_assignees(new_parts), wr["id"]),
                            )
                conn.commit()
                return self._send_json(200, {"ok": True})

            # PUT /api/work-titles/<id>
            m = re.match(r"^/api/work-titles/(\d+)$", path)
            if m:
                t_id = int(m.group(1))
                cur = conn.cursor()
                old_row = cur.execute("SELECT * FROM work_titles WHERE id = ?", (t_id,)).fetchone()
                if not old_row:
                    return self._send_json(404, {"error": "Work title not found"})
                title_txt = (data.get("title") or "").strip()
                if not title_txt:
                    return self._send_json(400, {"error": "กรุณาระบุชื่อเรื่อง"})
                dup = cur.execute("SELECT id FROM work_titles WHERE TRIM(title) = ? AND id != ?", (title_txt, t_id)).fetchone()
                if dup:
                    return self._send_json(400, {"error": "มีชื่อเรื่องนี้อยู่แล้ว"})
                wg = (data.get("work_group") or "").strip().upper()
                note = (data.get("note") or "").strip()
                cur.execute(
                    "UPDATE work_titles SET title = ?, work_group = ?, note = ? WHERE id = ?",
                    (title_txt, wg, note, t_id),
                )
                if old_row["title"].strip() != title_txt:
                    cur.execute(
                        "UPDATE work_orders SET title = ? WHERE TRIM(title) = TRIM(?)",
                        (title_txt, old_row["title"]),
                    )
                conn.commit()
                return self._send_json(200, {"ok": True})

            # PUT /api/committees/<id>
            m = re.match(r"^/api/committees/(\d+)$", path)
            if m:
                oid = int(m.group(1))
                cur = conn.cursor()
                old_row = cur.execute("SELECT * FROM committee_orders WHERE id = ?", (oid,)).fetchone()
                if not old_row:
                    return self._send_json(404, {"error": "Committee order not found"})
                order_no = str(data.get("order_no") or "").strip()
                order_title = str(data.get("order_title") or "").strip()
                if not order_no and not order_title:
                    return self._send_json(400, {"error": "กรุณาระบุเลขที่คำสั่งหรือชื่อชุดคำสั่ง"})
                eff_period = int(data.get("effective_from_period") or 1)
                if eff_period < 1:
                    return self._send_json(400, {"error": "งวดที่มีผลต้องตั้งแต่ 1 ขึ้นไป"})
                if not order_title:
                    order_title = f"ชุดคำสั่งงวดที่ {eff_period}"
                target_pid = int(data.get("project_id") or old_row["project_id"])
                cur.execute("""
                    UPDATE committee_orders SET
                        project_id = ?, order_no = ?, order_date = ?, order_title = ?, order_subject = ?,
                        duties = ?, signer_name = ?, signer_position = ?, effective_from_period = ?, is_active = ?, note = ?
                    WHERE id = ?
                """, (
                    target_pid,
                    order_no,
                    str(data.get("order_date") or "").strip(),
                    order_title,
                    str(data.get("order_subject") or "").strip(),
                    str(data.get("duties") or "").strip(),
                    str(data.get("signer_name") or "").strip(),
                    str(data.get("signer_position") or "").strip(),
                    eff_period,
                    1 if int(data.get("is_active", 1)) else 0,
                    str(data.get("note") or "").strip(),
                    oid,
                ))
                if "members" in data and isinstance(data["members"], list):
                    _save_committee_members(conn, oid, data["members"])
                conn.commit()
                return self._send_json(200, {"ok": True, "committee": get_committee_order_detail(conn, oid)})

            return self._send_json(404, {"error": "PUT endpoint not found"})
        except Exception as e:
            return self._handle_api_exception(e)
        finally:
            conn.close()

    def do_DELETE(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        conn = get_conn()
        try:
            m = re.match(r"^/api/work-orders/(\d+)$", path)
            if m:
                conn.execute("DELETE FROM work_orders WHERE id = ?", (int(m.group(1)),))
                conn.commit()
                return self._send_json(200, {"ok": True})

            m = re.match(r"^/api/unit-rates/(\d+)$", path)
            if m:
                conn.execute("DELETE FROM unit_rates WHERE id = ?", (int(m.group(1)),))
                conn.commit()
                return self._send_json(200, {"ok": True})

            m = re.match(r"^/api/contacts/(\d+)$", path)
            if m:
                conn.execute("DELETE FROM contacts WHERE id = ?", (int(m.group(1)),))
                conn.commit()
                return self._send_json(200, {"ok": True})

            m = re.match(r"^/api/assignees/(\d+)$", path)
            if m:
                conn.execute("DELETE FROM assignees WHERE id = ?", (int(m.group(1)),))
                conn.commit()
                return self._send_json(200, {"ok": True})

            m = re.match(r"^/api/work-titles/(\d+)$", path)
            if m:
                conn.execute("DELETE FROM work_titles WHERE id = ?", (int(m.group(1)),))
                conn.commit()
                return self._send_json(200, {"ok": True})

            m = re.match(r"^/api/committees/(\d+)$", path)
            if m:
                conn.execute("DELETE FROM committee_orders WHERE id = ?", (int(m.group(1)),))
                conn.commit()
                return self._send_json(200, {"ok": True})

            return self._send_json(404, {"error": "DELETE endpoint not found"})
        except Exception as e:
            return self._handle_api_exception(e)
        finally:
            conn.close()


def _is_server_running(host, port):
    """Return True if an existing NUMAP server instance is already responding."""
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    for endpoint in ("/api/health", "/api/projects"):
        try:
            with opener.open(f"http://{host}:{port}{endpoint}", timeout=1.5) as resp:
                if resp.status == 200:
                    return True
        except Exception:
            pass
    return False


def run_server(host="127.0.0.1", port=8765, open_browser=False):
    _disable_windows_quickedit()
    url = f"http://{host}:{port}"
    if _is_server_running(host, port):
        print(f"NUMAP In-House Web App is already running at {url}")
        if open_browser:
            webbrowser.open(url)
        return 0

    init_db()
    seed_default_unit_rates()
    ensure_dsn_unit_rates()
    seed_default_assignees()
    seed_default_work_titles()
    seed_default_committees()
    srv = RobustThreadingHTTPServer((host, port), AppHandler)
    print(f"NUMAP In-House Web App running at {url}")
    if open_browser:
        threading.Thread(
            target=lambda: (time.sleep(0.2), webbrowser.open(url)),
            daemon=True,
        ).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(run_server(open_browser=("--open-browser" in sys.argv)))
