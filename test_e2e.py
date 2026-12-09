import http.client
import io
import json
import threading
import urllib.error
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from http.server import ThreadingHTTPServer
import openpyxl

from db import (
    get_conn, init_db, seed_default_unit_rates, ensure_dsn_unit_rates,
    seed_default_assignees, seed_default_work_titles, seed_default_committees
)
from server import AppHandler


NO_PROXY_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def http_req(base_url, path, method="GET", body=None):
    url = base_url + path
    data = json.dumps(body).encode("utf-8") if body is not None else None
    headers = {"Content-Type": "application/json"} if data is not None else {}
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    with NO_PROXY_OPENER.open(req, timeout=30) as resp:
        raw = resp.read()
        return resp.status, dict(resp.headers), raw


def run_tests():
    init_db()
    seed_default_unit_rates()
    ensure_dsn_unit_rates()
    seed_default_assignees()
    seed_default_work_titles()
    seed_default_committees()

    srv = ThreadingHTTPServer(("127.0.0.1", 0), AppHandler)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    base = f"http://127.0.0.1:{port}"
    print(f"Test server started at {base}")

    wo_id = None
    svy_id = None
    dsn_test_id = None
    assignee_id = None
    title_id = None
    cm_amend_id = None
    cm_dup_id = None
    contact_test_id = None
    try:
        # 1. Static assets, health check, and HTTP/1.1 keep-alive
        for p in ["/", "/styles.css", "/app.js", "/favicon.ico"]:
            st, hdrs, raw = http_req(base, p)
            assert st == 200 and len(raw) > 50, f"Static {p} failed"
            if p == "/":
                cc = hdrs.get("Cache-Control", "")
                assert "no-cache" in cc.lower(), f"Expected no-cache on /, got {cc!r}"

        st, _, raw = http_req(base, "/api/health")
        assert st == 200 and json.loads(raw).get("ok") is True, f"Health check failed: {raw}"

        ka_conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
        try:
            for p in ["/", "/styles.css", "/app.js", "/api/projects"]:
                ka_conn.request("GET", p, headers={"Connection": "keep-alive"})
                ka_resp = ka_conn.getresponse()
                ka_body = ka_resp.read()
                assert ka_resp.status == 200 and len(ka_body) > 100, f"Keep-alive {p} failed: {ka_resp.status}"
        finally:
            ka_conn.close()
        print("[PASS] Static UI assets, /api/health, favicon, and HTTP/1.1 keep-alive verified")

        # 2. Projects, Unit Rates, Contacts
        st, _, raw = http_req(base, "/api/projects")
        projects = json.loads(raw)["projects"]
        assert len(projects) >= 2
        ih27 = next(p for p in projects if p["code"] == "IH-27")
        ih28 = next(p for p in projects if p["code"] == "IH-28")

        st, _, raw = http_req(base, "/api/unit-rates")
        rates = json.loads(raw)["unit_rates"]
        assert len(rates) >= 40
        dsn_rates = [r for r in rates if r["work_group"] == "DSN"]
        assert len(dsn_rates) >= 19
        assert all(abs(r["inhouse_factor"] - 0.6) < 0.001 for r in dsn_rates), dsn_rates
        dsn_names = {r["item_name"] for r in dsn_rates}
        assert "ค่าออกแบบระบบระบายน้ำ" in dsn_names and "Man Charge ด้านออกแบบ" in dsn_names

        st, _, raw = http_req(base, "/api/contacts")
        contacts = json.loads(raw)["contacts"]
        assert len(contacts) >= 90

        st, _, raw = http_req(base, "/api/assignees")
        assignees = json.loads(raw)["assignees"]
        assert len(assignees) >= 5

        st, _, raw = http_req(base, "/api/work-titles")
        work_titles = json.loads(raw)["work_titles"]
        assert len(work_titles) >= 6
        assert all(t["title"].strip().upper() not in ("DSN", "SVY", "DWG", "MMP") for t in work_titles)
        print(f"[PASS] Core metadata loaded ({len(projects)} projects, {len(rates)} rates, {len(contacts)} contacts, {len(assignees)} assignees, {len(work_titles)} titles)")

        # 3. Dashboard for IH-27
        st, _, raw = http_req(base, f"/api/projects/{ih27['id']}/dashboard")
        dash = json.loads(raw)
        assert dash["total_work_orders"] >= 150
        assert len(dash["period_summaries"]) == 11
        print(f"[PASS] Dashboard API ({dash['total_work_orders']} ROs)")

        # 4. CRUD Work Order + BOQ on IH-28 + Auto-Balance + Save Claims
        ih28_p1 = ih28["periods"][0]["id"]
        st, _, raw = http_req(base, f"/api/periods/{ih28_p1}/simulator")
        base_sim_total = json.loads(raw)["table_4_1"]["total_this_value"]
        delivered_summary = "ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ และจัดส่งให้เจ้าหน้าที่ กทม. เรียบร้อยแล้ว"
        progress_summary = "ถึงวันที่ 16 ธันวาคม 2569 ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ 60%"

        # Test Assignee CRUD + rename propagation
        st, _, raw = http_req(base, "/api/assignees", method="POST", body={
            "name": "__TEST_ASSIGNEE_1__",
            "work_group": "DSN",
            "note": "temp test",
        })
        assert st == 200
        assignee_id = json.loads(raw)["id"]

        # Duplicate assignee and comma-containing assignee name should fail with 400
        try:
            http_req(base, "/api/assignees", method="POST", body={"name": "__TEST_ASSIGNEE_1__"})
            assert False, "Expected duplicate assignee to return 400"
        except urllib.error.HTTPError as e:
            assert e.code == 400

        try:
            http_req(base, "/api/assignees", method="POST", body={"name": "BAD, NAME"})
            assert False, "Expected comma in assignee name to return 400"
        except urllib.error.HTTPError as e:
            assert e.code == 400

        # Test contact creation with agency_code = สก. -> สำนักงานเลขานุการ
        st, _, raw = http_req(base, "/api/contacts", method="POST", body={
            "display_name": "คุณทดสอบ สก.",
            "agency_code": "สก.",
            "sub_agency": "ฝ่ายทั่วไป",
            "position": "เจ้าหน้าที่ทดสอบ",
        })
        assert st == 200
        contact_test_id = json.loads(raw)["id"]
        st, _, raw = http_req(base, "/api/contacts")
        test_contact = next(c for c in json.loads(raw)["contacts"] if c["id"] == contact_test_id)
        assert test_contact["agency_code"] == "สก." and test_contact["agency_full_name"] == "สำนักงานเลขานุการ", test_contact
        print("[PASS] Contact agency สก. -> สำนักงานเลขานุการ verified")

        st, _, raw = http_req(base, "/api/work-titles", method="POST", body={
            "title": "__TEST_TITLE_1__",
            "work_group": "DSN",
            "note": "temp test",
        })
        assert st == 200
        title_id = json.loads(raw)["id"]

        # Duplicate work title should fail with 400
        try:
            http_req(base, "/api/work-titles", method="POST", body={"title": "__TEST_TITLE_1__"})
            assert False, "Expected duplicate work title to return 400"
        except urllib.error.HTTPError as e:
            assert e.code == 400

        st, _, raw = http_req(base, "/api/work-orders", method="POST", body={
            "project_id": ih28["id"],
            "work_group": "DSN",
            "title": "__TEST_TITLE_1__",
            "project_name": "ถนนทดสอบสาย 1",
            "description": "ร่วมออกแบบรายละเอียดถนนทดสอบสาย 1 ความยาว 2 กม.",
            "request_date": "2026-12-05",
            "contact_name": contacts[0]["display_name"],
            "agency_code": "สวก.",
            "assign_to": "__TEST_ASSIGNEE_1__, SV Team",
            "actual_pct": 100,
            "result_summary": delivered_summary,
            "created_period_no": 1,
            "initial_claim_pct": 100,
            "boq_items": [
                {
                    "item_name": "ออกแบบถนน รายละเอียด (หลังหักสำรวจ 10%)",
                    "quantity": 3.0,
                    "unit": "กม.",
                    "unit_price": 757830.0,
                    "inhouse_factor": 0.60,
                    "base_fee": 0.0,
                    "calc_type": "standard",
                }
            ],
        })
        created_ro = json.loads(raw)
        wo_id = created_ro["id"]
        expected_est = round(3.0 * 757830.0 * 0.60, 2)  # 1,364,094.00
        assert abs(created_ro["estimated_value"] - expected_est) < 0.01, created_ro

        # Rename assignee and verify propagation to work order
        st, _, _ = http_req(base, f"/api/assignees/{assignee_id}", method="PUT", body={
            "name": "__TEST_ASSIGNEE_2__",
            "work_group": "SVY",
            "note": "renamed",
        })
        assert st == 200
        st, _, raw = http_req(base, f"/api/projects/{ih28['id']}/work-orders")
        ih28_wos = json.loads(raw)["work_orders"]
        updated_ro = next(w for w in ih28_wos if w["id"] == wo_id)
        assert updated_ro["assign_to"] == "__TEST_ASSIGNEE_2__, SV Team", updated_ro
        print("[PASS] Multi-assignee CRUD + comma/duplicate rejection + rename propagation verified")

        # Rename work title and verify propagation to work order
        st, _, _ = http_req(base, f"/api/work-titles/{title_id}", method="PUT", body={
            "title": "__TEST_TITLE_2__",
            "work_group": "DSN",
            "note": "renamed",
        })
        assert st == 200
        st, _, raw = http_req(base, f"/api/projects/{ih28['id']}/work-orders")
        ih28_wos = json.loads(raw)["work_orders"]
        updated_ro = next(w for w in ih28_wos if w["id"] == wo_id)
        assert updated_ro["title"] == "__TEST_TITLE_2__", updated_ro
        print("[PASS] Work Title CRUD + duplicate rejection + rename propagation verified")

        # Add a second RO with svy_area_tiered on IH-28 Period 1 (47.5 rai -> 180,562.50) and option 2 result_summary
        st, _, raw = http_req(base, "/api/work-orders", method="POST", body={
            "project_id": ih28["id"],
            "work_group": "SVY",
            "title": "ทดสอบสำรวจพื้นที่",
            "project_name": "พื้นที่ทดสอบ 47.5 ไร่",
            "description": "สำรวจพื้นที่ภูมิประเทศ 47.5 ไร่",
            "request_date": "2026-12-06",
            "contact_name": contacts[1]["display_name"],
            "agency_code": "กสด.",
            "assign_to": "__TEST_ASSIGNEE_2__",
            "actual_pct": 60,
            "result_summary": progress_summary,
            "created_period_no": 1,
            "initial_claim_pct": 100,
            "boq_items": [
                {
                    "item_name": "สำรวจพื้นที่ภูมิประเทศ (คิดแบบขั้นบันไดตามไร่)",
                    "quantity": 47.5,
                    "unit": "ไร่",
                    "unit_price": 880.0,
                    "inhouse_factor": 1.0,
                    "base_fee": 7030.0,
                    "calc_type": "svy_area_tiered",
                }
            ],
        })
        created_svy = json.loads(raw)
        svy_id = created_svy["id"]
        assert abs(created_svy["estimated_value"] - 180562.50) < 0.01, created_svy

        # Test Simulator & Auto-Balance down to ~1,000,000 (dry-run so existing IH-28 claims stay intact)
        st, _, raw = http_req(base, f"/api/periods/{ih28_p1}/simulator")
        sim = json.loads(raw)
        assert abs(sim["table_4_1"]["total_this_value"] - (base_sim_total + expected_est + 180562.50)) < 1.0

        st, _, raw = http_req(base, f"/api/periods/{ih28_p1}/auto-balance", method="POST", body={
            "target_amount": 1000000,
            "apply": False,
        })
        bal = json.loads(raw)
        assert bal["achieved_value"] < sim["table_4_1"]["total_this_value"], f"Auto-balance did not reduce value: {bal}"
        assert all(0 <= x["claimed_pct"] <= 100 for x in bal["items"])

        # Export ZIP for IH-28 Period 1 & IH-27 Period 1 & IH-27 Period 11
        ih27_p1 = next(p["id"] for p in ih27["periods"] if p["period_no"] == 1)
        ih27_p11 = next(p["id"] for p in ih27["periods"] if p["period_no"] == 11)

        for label, pid, expected_pno in [
            ("IH-27 Period 1", ih27_p1, 1),
            ("IH-27 Period 11", ih27_p11, 11),
            ("IH-28 Period 1", ih28_p1, 1),
        ]:
            st, hdrs, zbytes = http_req(base, f"/api/periods/{pid}/export-zip")
            assert st == 200
            with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zf:
                names = zf.namelist()
                word_files = [n for n in names if n.startswith("Word/") and n.endswith(".docx")]
                excel_files = [n for n in names if n.startswith("Excel/") and n.endswith(".xlsx")]
                assert len(word_files) == 6, f"{label}: expected 6 word files, got {word_files}"
                assert len(excel_files) == 4, f"{label}: expected 4 excel files, got {excel_files}"

                # Validate every Word XML part and embedded Excel
                for wf in word_files:
                    wb_bytes = zf.read(wf)
                    with zipfile.ZipFile(io.BytesIO(wb_bytes), "r") as wzip:
                        for part in wzip.namelist():
                            if part.endswith(".xml"):
                                root = ET.fromstring(wzip.read(part))
                                if part == "word/document.xml" and expected_pno == 11:
                                    txt = "".join(root.itertext())
                                    if "บทที่2_ตาราง" in wf or "สารบัญ" in wf:
                                        assert "งวดที่ 11" in txt and "งวดที่ 111" not in txt, f"Bad งวดที่ 11 in {wf}"
                                    elif "บทที่3" in wf:
                                        assert "1 กันยายน 2569" in txt, f"Expected Sep 2569 in {wf}"
                                elif part == "word/header2.xml" and expected_pno == 11:
                                    htxt = "".join(root.itertext())
                                    assert "งวดที่ 11" in htxt and "งวดที่ 111" not in htxt, f"Bad header งวดที่ 11 in {wf}: {htxt}"
                                if label == "IH-28 Period 1" and part == "word/document.xml":
                                    txt = "".join(root.itertext())
                                    if "บทที่4" in wf:
                                        assert "2,342,230.00" in txt, f"Expected 2,342,230.00 in {wf}"
                                    elif "บทที่2_ตาราง" in wf or "สารบัญ" in wf:
                                        assert "17 พฤศจิกายน 2569" in txt, f"Expected 17 พฤศจิกายน 2569 in {wf}"
                                    elif "บทที่2_ตัวอย่างงาน" in wf:
                                        assert delivered_summary in txt, f"Expected Option 1 summary in {wf}"
                                        assert progress_summary in txt, f"Expected Option 2 summary in {wf}"
                                        assert f"({delivered_summary})" not in txt, f"Double-wrapped Option 1 summary in {wf}"
                                        assert f"({progress_summary})" not in txt, f"Double-wrapped Option 2 summary in {wf}"
                                    elif "รายชื่อคณะกรรมการตรวจรับ" in wf:
                                        assert "นายประสิทธิ์ สถาปนฤทธิ์" in txt, f"Missing chairman in {wf}"
                                        assert "นางสาวกุสุมา เกิดกุล" in txt, f"Missing 6th member in {wf}"
                                        assert "ประธานกรรมการฯ" in txt, f"Missing chairman role in {wf}"
                                        assert "๑๑๖/๒๕๖๙" in txt, f"Missing order no in {wf}"
                            elif part.startswith("word/embeddings/") and part.endswith(".xlsx"):
                                openpyxl.load_workbook(io.BytesIO(wzip.read(part)))

                # Validate all exported Excels
                for ef in excel_files:
                    ewb = openpyxl.load_workbook(io.BytesIO(zf.read(ef)), data_only=False)
                    assert len(ewb.sheetnames) >= 2
                    if "สรุปตาราง_Report_" in ef:
                        assert "คณะกรรมการตรวจรับ" in ewb.sheetnames, f"Missing committee sheet in {ef}: {ewb.sheetnames}"
                        if label == "IH-28 Period 1":
                            ws_cm = ewb["คณะกรรมการตรวจรับ"]
                            cm_vals = "\n".join(str(v) for row in ws_cm.iter_rows(values_only=True) for v in row if v is not None)
                            for expected_name in [
                                "นายประสิทธิ์ สถาปนฤทธิ์",
                                "นางสาวหรรษา อมาตยกุล",
                                "นายวิชัย กังวานศุภมงคล",
                                "นายธนู ธาระเขตต์",
                                "นายณรงค์รัฐ โมกขะสมิต",
                                "นางสาวกุสุมา เกิดกุล",
                            ]:
                                assert expected_name in cm_vals, f"Missing {expected_name} in {ef} committee sheet"
                    if "สรุปมูลค่างาน_" in ef:
                        ws_dsn = ewb["dsn"]
                        dsn_hdrs = [ws_dsn.cell(3, c).value for c in range(1, 14)]
                        assert "มูลค่างานออกแบบ 100% (บาท)" in dsn_hdrs, dsn_hdrs
                        assert "ส่วนลดปรับยอด (บาท)" in dsn_hdrs, dsn_hdrs
                        assert "รวมมูลค่างาน Inhouse 60% (บาท)" in dsn_hdrs, dsn_hdrs
            print(f"[PASS] ZIP Export verified for {label} ({len(zbytes):,} bytes, 6 Word + 4 Excel)")

        # 5. Progress floor enforcement & Copy-Source APIs
        ih28_p2 = ih28["periods"][1]["id"]
        st, _, _ = http_req(base, f"/api/periods/{ih28_p1}/claims", method="POST", body={
            "claims": [{
                "work_order_id": svy_id,
                "claimed_pct": 60,
                "is_deferred": 0,
                "note": "",
            }]
        })
        assert st == 200

        st, _, raw = http_req(base, f"/api/projects/{ih28['id']}/work-orders?period_id={ih28_p2}")
        wos_p2 = json.loads(raw)["work_orders"]
        svy_p2 = next(w for w in wos_p2 if w["id"] == svy_id)
        assert abs(svy_p2["min_actual_pct"] - 60.0) < 0.01, svy_p2

        try:
            http_req(base, f"/api/work-orders/{svy_id}", method="PUT", body={
                "work_group": svy_p2["work_group"],
                "ro_number": svy_p2["ro_number"],
                "created_period_no": svy_p2["created_period_no"],
                "active_period_no": 2,
                "title": svy_p2["title"],
                "project_name": svy_p2["project_name"],
                "description": svy_p2["description"],
                "contact_name": svy_p2["contact_name"],
                "agency_code": svy_p2["agency_code"],
                "assign_to": svy_p2["assign_to"],
                "actual_pct": 50,
                "result_summary": "ถึงวันที่ 16 มกราคม 2570 ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ 50%",
                "boq_items": svy_p2["boq_items"],
            })
            assert False, "Expected actual_pct < min_actual_pct to return 400"
        except urllib.error.HTTPError as e:
            assert e.code == 400

        st, _, _ = http_req(base, f"/api/work-orders/{svy_id}", method="PUT", body={
            "work_group": svy_p2["work_group"],
            "ro_number": svy_p2["ro_number"],
            "created_period_no": svy_p2["created_period_no"],
            "active_period_no": 2,
            "title": svy_p2["title"],
            "project_name": svy_p2["project_name"],
            "description": svy_p2["description"],
            "contact_name": svy_p2["contact_name"],
            "agency_code": svy_p2["agency_code"],
            "assign_to": svy_p2["assign_to"],
            "actual_pct": 80,
            "result_summary": "ถึงวันที่ 16 มกราคม 2570 ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ 80%",
            "boq_items": svy_p2["boq_items"],
        })
        assert st == 200
        print("[PASS] Progress floor enforcement (60% -> reject 50%, allow 80%) verified")

        st, _, raw = http_req(base, f"/api/work-orders/copy-sources?project_id={ih28['id']}")
        sources = json.loads(raw)["sources"]
        assert any(s["id"] == wo_id and s["ro_code"].startswith("RO.DSN-") for s in sources)
        st, _, raw = http_req(base, f"/api/work-orders/{wo_id}")
        single_wo = json.loads(raw)["work_order"]
        assert single_wo["id"] == wo_id and len(single_wo["boq_items"]) == 1 and single_wo["ro_code"].startswith("RO.DSN-")
        print("[PASS] Copy-source APIs verified")

        # 6. DSN 60% BOQ + Manual Estimate verification
        st, _, raw = http_req(base, "/api/work-orders", method="POST", body={
            "project_id": ih28["id"],
            "work_group": "DSN",
            "title": "ร่วมออกแบบรายละเอียด",
            "project_name": "โครงการทดสอบเหมา 60%",
            "description": "ร่วมออกแบบรายละเอียดโครงการทดสอบเหมา 60%",
            "request_date": "2026-12-07",
            "contact_name": contacts[0]["display_name"],
            "agency_code": "สวก.",
            "actual_pct": 100,
            "created_period_no": 1,
            "manual_raw_value": 1000000.0,
            "boq_items": [],
        })
        assert st == 200
        dsn_res = json.loads(raw)
        dsn_test_id = dsn_res["id"]
        assert abs(dsn_res["estimated_value"] - 600000.0) < 0.01, dsn_res

        st, _, raw = http_req(base, f"/api/work-orders/{dsn_test_id}")
        dsn_wo = json.loads(raw)["work_order"]

        # Test manual estimate + 30% discount -> 1,000,000 * 0.6 * 0.7 = 420,000
        st, _, raw = http_req(base, f"/api/work-orders/{dsn_test_id}", method="PUT", body={
            "work_group": "DSN",
            "ro_number": dsn_wo["ro_number"],
            "created_period_no": 1,
            "title": dsn_wo["title"],
            "project_name": dsn_wo["project_name"],
            "description": dsn_wo["description"],
            "contact_name": dsn_wo["contact_name"],
            "agency_code": dsn_wo["agency_code"],
            "actual_pct": 100,
            "manual_raw_value": 1000000.0,
            "discount_type": "pct",
            "discount_value": 30,
            "boq_items": [],
        })
        assert st == 200
        dsn_pct_upd = json.loads(raw)
        assert abs(dsn_pct_upd["estimated_value"] - 420000.0) < 0.01, dsn_pct_upd
        st, _, raw = http_req(base, f"/api/work-orders/{dsn_test_id}")
        dsn_wo_pct = json.loads(raw)["work_order"]
        assert abs(dsn_wo_pct["raw_estimated_value"] - 1000000.0) < 0.01, dsn_wo_pct
        assert dsn_wo_pct["discount_type"] == "pct" and abs(dsn_wo_pct["discount_value"] - 30.0) < 0.01, dsn_wo_pct

        # Test BOQ + fixed Baht discount -> 271,908 - 71,908 = 200,000
        st, _, raw = http_req(base, f"/api/work-orders/{dsn_test_id}", method="PUT", body={
            "work_group": "DSN",
            "ro_number": dsn_wo["ro_number"],
            "created_period_no": 1,
            "title": dsn_wo["title"],
            "project_name": dsn_wo["project_name"],
            "description": dsn_wo["description"],
            "contact_name": dsn_wo["contact_name"],
            "agency_code": dsn_wo["agency_code"],
            "actual_pct": 100,
            "discount_type": "amount",
            "discount_value": 71908.0,
            "boq_items": [{
                "item_name": "ออกแบบสะพาน Geo. เบื้องต้น (หลังหักสำรวจ 10%)",
                "quantity": 498.0,
                "unit": "ม.",
                "unit_price": 910.0,
                "inhouse_factor": 0.60,
                "base_fee": 0.0,
                "calc_type": "standard",
            }],
        })
        assert st == 200
        dsn_upd = json.loads(raw)
        assert abs(dsn_upd["estimated_value"] - 200000.0) < 0.01, dsn_upd
        st, _, raw = http_req(base, f"/api/work-orders/{dsn_test_id}")
        dsn_wo_amt = json.loads(raw)["work_order"]
        assert abs(dsn_wo_amt["raw_estimated_value"] - 453180.0) < 0.01, dsn_wo_amt
        assert dsn_wo_amt["discount_type"] == "amount" and abs(dsn_wo_amt["discount_value"] - 71908.0) < 0.01, dsn_wo_amt

        # Test invalid discounts rejected with 400
        for bad_type, bad_val in [("amount", -5), ("pct", 120)]:
            try:
                http_req(base, f"/api/work-orders/{dsn_test_id}", method="PUT", body={
                    "work_group": "DSN",
                    "ro_number": dsn_wo["ro_number"],
                    "created_period_no": 1,
                    "title": dsn_wo["title"],
                    "project_name": dsn_wo["project_name"],
                    "description": dsn_wo["description"],
                    "contact_name": dsn_wo["contact_name"],
                    "agency_code": dsn_wo["agency_code"],
                    "actual_pct": 100,
                    "discount_type": bad_type,
                    "discount_value": bad_val,
                    "boq_items": [],
                })
                assert False, f"Expected invalid discount ({bad_type}={bad_val}) to return 400"
            except urllib.error.HTTPError as e:
                assert e.code == 400

        print("[PASS] DSN 60% Inhouse BOQ, manual estimate & discounts (% and Baht) verified")

        # 7. Inspection Committee CRUD, Period Resolution, Duplication & Snapshot Isolation
        st, _, raw = http_req(base, f"/api/projects/{ih28['id']}/committees")
        assert st == 200
        ih28_committees = json.loads(raw)["committees"]
        assert len(ih28_committees) >= 1
        base_cm = ih28_committees[0]
        assert len(base_cm["members"]) == 6, base_cm

        st, hdrs, docx_bytes = http_req(base, f"/api/periods/{ih28_p1}/export-file?type=committee")
        assert st == 200 and len(docx_bytes) > 500
        with zipfile.ZipFile(io.BytesIO(docx_bytes), "r") as wzip:
            doc_xml = ET.fromstring(wzip.read("word/document.xml"))
            doc_txt = "".join(doc_xml.itertext())
            assert "นายประสิทธิ์ สถาปนฤทธิ์" in doc_txt
            assert "นางสาวกุสุมา เกิดกุล" in doc_txt

        # Add a mid-project amendment order effective from period 6
        st, _, raw = http_req(base, f"/api/projects/{ih28['id']}/committees", method="POST", body={
            "order_no": "คำสั่ง กรุงเทพมหานคร ที่ ๙๙๙/๒๕๗๐",
            "order_date": "2027-04-01",
            "order_title": "ชุดที่ 2 (แก้ไขเพิ่มเติมงวดที่ 6)",
            "order_subject": "แก้ไขเปลี่ยนแปลงกรรมการตรวจรับพัสดุ",
            "duties": "ตรวจรับงานตามสัญญา",
            "signer_name": "นายประสิทธิ์ สถาปนฤทธิ์",
            "signer_position": "รองผู้อำนวยการสำนักการโยธา",
            "effective_from_period": 6,
            "is_active": 1,
            "members": [
                {
                    "prefix": "นาย",
                    "first_name": "ทดสอบ",
                    "last_name": "ประธานใหม่",
                    "position_text": "รองผู้อำนวยการสำนักการโยธา",
                    "agency_text": "สำนักการโยธา",
                    "role": "ประธานกรรมการฯ",
                },
                {
                    "prefix": "นางสาว",
                    "first_name": "ทดสอบ",
                    "last_name": "กรรมการใหม่",
                    "position_text": "วิศวกรโยธาชำนาญการพิเศษ",
                    "agency_text": "สำนักงานวิศวกรรมทาง",
                    "role": "กรรมการ",
                },
            ],
        })
        assert st == 200
        cm_amend_id = json.loads(raw)["id"]

        ih28_p6 = next(p["id"] for p in ih28["periods"] if p["period_no"] == 6)
        st, _, raw = http_req(base, f"/api/periods/{ih28_p1}/report-preview")
        prev_p1 = json.loads(raw)["committee"]
        assert prev_p1["id"] == base_cm["id"] and len(prev_p1["members"]) == 6

        st, _, raw = http_req(base, f"/api/periods/{ih28_p6}/report-preview")
        prev_p6 = json.loads(raw)["committee"]
        assert prev_p6["id"] == cm_amend_id and len(prev_p6["members"]) == 2
        assert prev_p6["members"][0]["full_name"] == "นายทดสอบ ประธานใหม่"

        # Duplicate base committee to IH-27 and edit its member position to verify snapshot isolation
        st, _, raw = http_req(base, f"/api/committees/{base_cm['id']}/duplicate", method="POST", body={
            "target_project_id": ih27["id"],
            "effective_from_period": 1,
            "order_no": "คำสั่งทดสอบ IH-27",
            "order_title": "ชุดทดสอบ IH-27",
        })
        assert st == 200
        dup_cm = json.loads(raw)["committee"]
        cm_dup_id = dup_cm["id"]
        assert dup_cm["project_id"] == ih27["id"] and len(dup_cm["members"]) == 6

        edited_members = dup_cm["members"]
        edited_members[0]["position_text"] = "ตำแหน่งทดสอบที่แก้ไขเฉพาะ IH-27"
        st, _, _ = http_req(base, f"/api/committees/{cm_dup_id}", method="PUT", body={
            "project_id": ih27["id"],
            "order_no": dup_cm["order_no"],
            "order_date": dup_cm["order_date"],
            "order_title": dup_cm["order_title"],
            "order_subject": dup_cm["order_subject"],
            "duties": dup_cm["duties"],
            "signer_name": dup_cm["signer_name"],
            "signer_position": dup_cm["signer_position"],
            "effective_from_period": 1,
            "is_active": 1,
            "members": edited_members,
        })
        assert st == 200

        st, _, raw = http_req(base, f"/api/periods/{ih27_p1}/report-preview")
        ih27_cm = json.loads(raw)["committee"]
        assert ih27_cm["members"][0]["position_text"] == "ตำแหน่งทดสอบที่แก้ไขเฉพาะ IH-27"

        st, _, raw = http_req(base, f"/api/committees/{base_cm['id']}")
        orig_cm = json.loads(raw)["committee"]
        assert orig_cm["members"][0]["position_text"] == "รองผู้อำนวยการสำนักการโยธา", orig_cm["members"][0]
        print("[PASS] Inspection Committee CRUD, period resolution, duplication & snapshot isolation verified")

        # Cleanup temporary test ROs & committees in finally
        print("\nALL END-TO-END TESTS PASSED SUCCESSFULLY!")
    finally:
        if cm_amend_id:
            try:
                http_req(base, f"/api/committees/{cm_amend_id}", method="DELETE")
            except Exception:
                pass
        if cm_dup_id:
            try:
                http_req(base, f"/api/committees/{cm_dup_id}", method="DELETE")
            except Exception:
                pass
        if wo_id:
            try:
                http_req(base, f"/api/work-orders/{wo_id}", method="DELETE")
            except Exception:
                pass
        if svy_id:
            try:
                http_req(base, f"/api/work-orders/{svy_id}", method="DELETE")
            except Exception:
                pass
        if dsn_test_id:
            try:
                http_req(base, f"/api/work-orders/{dsn_test_id}", method="DELETE")
            except Exception:
                pass
        if assignee_id:
            try:
                http_req(base, f"/api/assignees/{assignee_id}", method="DELETE")
            except Exception:
                pass
        if contact_test_id:
            try:
                http_req(base, f"/api/contacts/{contact_test_id}", method="DELETE")
            except Exception:
                pass
        if title_id:
            try:
                http_req(base, f"/api/work-titles/{title_id}", method="DELETE")
            except Exception:
                pass
        srv.shutdown()
        srv.server_close()


if __name__ == "__main__":
    run_tests()
