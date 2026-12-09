import os
import sqlite3
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "numap.db")

THAI_MONTHS_SHORT = [
    "", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.",
    "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."
]

THAI_MONTHS_FULL = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"
]

AGENCY_FULL_NAMES = {
    "สวก.": "สำนักงานวิศวกรรมทาง",
    "สอบ.": "สำนักงานออกแบบ",
    "สกบ.": "สำนักงานก่อสร้างและบูรณะ",
    "กสด.": "กองสำรวจและแผนที่ที่ดิน",
    "สจก.": "สำนักงานจัดกรรมสิทธิ์",
    "กผภ.": "กองแผนงานและประสานสาธารณูปโภค",
    "กคส.": "กองควบคุมการก่อสร้าง",
    "สคอ.": "สำนักงานควบคุมอาคาร",
    "สก.": "สำนักงานเลขานุการ",
    "สนย.": "สำนักการโยธา",
}

GROUP_LABELS = {
    "DSN": "กลุ่มงานออกแบบและศึกษาความเหมาะสมโครงการ",
    "SVY": "กลุ่มงานสำรวจ",
    "DWG": "กลุ่มงานเขียนแบบ",
    "MMP": "กลุ่มงานการจัดการ แผนที่ ภาพถ่ายทางอากาศ",
}

GROUP_SHORT_LABELS = {
    "DSN": "1. ออกแบบ",
    "SVY": "2. สำรวจ",
    "DWG": "3. เขียนแบบ",
    "MMP": "4. การจัดการ",
}

GROUP_ORDER = ["DSN", "SVY", "DWG", "MMP"]

COMMITTEE_ROLES = [
    "ประธานกรรมการฯ",
    "รองประธานกรรมการ",
    "กรรมการ",
    "กรรมการและเลขานุการ",
    "กรรมการและผู้ช่วยเลขานุการ",
]


def get_conn():
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=30.0, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout = 30000")
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    conn = get_conn()
    try:
        conn.execute("PRAGMA journal_mode = WAL")
    except sqlite3.Error:
        pass
    cur = conn.cursor()
    cur.executescript("""
    CREATE TABLE IF NOT EXISTS projects (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT NOT NULL UNIQUE,
        name TEXT NOT NULL,
        contract_value REAL NOT NULL DEFAULT 25698029.50,
        monthly_billing REAL NOT NULL DEFAULT 2336184.50,
        monthly_target REAL NOT NULL DEFAULT 2803421.40,
        total_periods INTEGER NOT NULL DEFAULT 11,
        is_active INTEGER NOT NULL DEFAULT 0,
        created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );

    CREATE TABLE IF NOT EXISTS periods (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
        period_no INTEGER NOT NULL,
        month_label TEXT NOT NULL,
        date_range_text TEXT NOT NULL,
        start_date TEXT NOT NULL,
        end_date TEXT NOT NULL,
        contract_amount REAL NOT NULL DEFAULT 2336184.50,
        target_amount REAL NOT NULL DEFAULT 2803421.40,
        status TEXT NOT NULL DEFAULT 'draft',
        UNIQUE(project_id, period_no)
    );

    CREATE TABLE IF NOT EXISTS contacts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        prefix TEXT DEFAULT '',
        first_name TEXT DEFAULT '',
        last_name TEXT DEFAULT '',
        display_name TEXT NOT NULL,
        agency_code TEXT NOT NULL DEFAULT '',
        agency_full_name TEXT NOT NULL DEFAULT '',
        sub_agency TEXT DEFAULT '',
        position TEXT DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS contact_history (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contact_id INTEGER NOT NULL REFERENCES contacts(id) ON DELETE CASCADE,
        agency_code TEXT NOT NULL DEFAULT '',
        agency_full_name TEXT NOT NULL DEFAULT '',
        sub_agency TEXT DEFAULT '',
        position TEXT DEFAULT '',
        effective_date TEXT NOT NULL DEFAULT '',
        note TEXT NOT NULL DEFAULT '',
        changed_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
    );

    CREATE TABLE IF NOT EXISTS unit_rates (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        work_group TEXT NOT NULL,
        category TEXT NOT NULL,
        item_name TEXT NOT NULL,
        unit TEXT NOT NULL,
        unit_price REAL NOT NULL DEFAULT 0,
        inhouse_factor REAL NOT NULL DEFAULT 1.0,
        base_fee REAL NOT NULL DEFAULT 0,
        calc_type TEXT NOT NULL DEFAULT 'standard',
        sort_order INTEGER NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS work_orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
        ro_number INTEGER NOT NULL,
        work_group TEXT NOT NULL,
        title TEXT NOT NULL DEFAULT '',
        project_name TEXT NOT NULL DEFAULT '',
        description TEXT NOT NULL,
        request_date TEXT NOT NULL DEFAULT '',
        contact_name TEXT NOT NULL DEFAULT '',
        agency_code TEXT NOT NULL DEFAULT '',
        sub_agency TEXT NOT NULL DEFAULT '',
        assign_to TEXT NOT NULL DEFAULT '',
        complete_date TEXT NOT NULL DEFAULT '',
        actual_pct REAL NOT NULL DEFAULT 0,
        estimated_value REAL NOT NULL DEFAULT 0,
        raw_estimated_value REAL NOT NULL DEFAULT 0,
        discount_type TEXT NOT NULL DEFAULT 'pct',
        discount_value REAL NOT NULL DEFAULT 0,
        result_summary TEXT NOT NULL DEFAULT '',
        contact_position TEXT NOT NULL DEFAULT '',
        created_period_no INTEGER NOT NULL DEFAULT 1,
        UNIQUE(project_id, ro_number)
    );

    CREATE TABLE IF NOT EXISTS ro_boq_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        work_order_id INTEGER NOT NULL REFERENCES work_orders(id) ON DELETE CASCADE,
        unit_rate_id INTEGER REFERENCES unit_rates(id) ON DELETE SET NULL,
        item_name TEXT NOT NULL,
        quantity REAL NOT NULL DEFAULT 0,
        unit TEXT NOT NULL DEFAULT '',
        unit_price REAL NOT NULL DEFAULT 0,
        inhouse_factor REAL NOT NULL DEFAULT 1.0,
        base_fee REAL NOT NULL DEFAULT 0,
        calc_type TEXT NOT NULL DEFAULT 'standard',
        total_amount REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS period_claims (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        period_id INTEGER NOT NULL REFERENCES periods(id) ON DELETE CASCADE,
        work_order_id INTEGER NOT NULL REFERENCES work_orders(id) ON DELETE CASCADE,
        claimed_pct REAL NOT NULL DEFAULT 0,
        claimed_value REAL NOT NULL DEFAULT 0,
        is_deferred INTEGER NOT NULL DEFAULT 0,
        note TEXT NOT NULL DEFAULT '',
        UNIQUE(period_id, work_order_id)
    );

    CREATE TABLE IF NOT EXISTS assignees (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL UNIQUE,
        work_group TEXT NOT NULL DEFAULT '',
        note TEXT NOT NULL DEFAULT '',
        sort_order INTEGER NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS work_titles (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT NOT NULL UNIQUE,
        work_group TEXT NOT NULL DEFAULT '',
        note TEXT NOT NULL DEFAULT '',
        sort_order INTEGER NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS committee_orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
        order_no TEXT NOT NULL DEFAULT '',
        order_date TEXT NOT NULL DEFAULT '',
        order_title TEXT NOT NULL DEFAULT '',
        order_subject TEXT NOT NULL DEFAULT '',
        duties TEXT NOT NULL DEFAULT '',
        signer_name TEXT NOT NULL DEFAULT '',
        signer_position TEXT NOT NULL DEFAULT '',
        effective_from_period INTEGER NOT NULL DEFAULT 1,
        is_active INTEGER NOT NULL DEFAULT 1,
        note TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
    );

    CREATE TABLE IF NOT EXISTS committee_members (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        committee_order_id INTEGER NOT NULL REFERENCES committee_orders(id) ON DELETE CASCADE,
        contact_id INTEGER REFERENCES contacts(id) ON DELETE SET NULL,
        sort_order INTEGER NOT NULL DEFAULT 1,
        prefix TEXT NOT NULL DEFAULT '',
        first_name TEXT NOT NULL DEFAULT '',
        last_name TEXT NOT NULL DEFAULT '',
        full_name TEXT NOT NULL DEFAULT '',
        position_text TEXT NOT NULL DEFAULT '',
        agency_text TEXT NOT NULL DEFAULT '',
        role TEXT NOT NULL DEFAULT 'กรรมการ',
        note TEXT NOT NULL DEFAULT ''
    );
    """)
    cols = {r[1] for r in cur.execute("PRAGMA table_info(work_orders)").fetchall()}
    if "contact_position" not in cols:
        cur.execute("ALTER TABLE work_orders ADD COLUMN contact_position TEXT NOT NULL DEFAULT ''")
    if "raw_estimated_value" not in cols:
        cur.execute("ALTER TABLE work_orders ADD COLUMN raw_estimated_value REAL NOT NULL DEFAULT 0")
    if "discount_type" not in cols:
        cur.execute("ALTER TABLE work_orders ADD COLUMN discount_type TEXT NOT NULL DEFAULT 'pct'")
    if "discount_value" not in cols:
        cur.execute("ALTER TABLE work_orders ADD COLUMN discount_value REAL NOT NULL DEFAULT 0")
    # Migrate legacy full name of สก. -> สำนักงานเลขานุการ
    for tbl in ("contacts", "contact_history"):
        cur.execute(
            f"UPDATE {tbl} SET agency_full_name = ? WHERE agency_code = 'สก.' AND agency_full_name IN ('', 'สก.', 'สำนักงานเลขานุการกรม')",
            (AGENCY_FULL_NAMES["สก."],),
        )
    conn.commit()
    conn.close()


def calculate_boq_item_raw(quantity, unit_price, base_fee=0.0, calc_type="standard"):
    q = float(quantity or 0)
    p = float(unit_price or 0)
    b = float(base_fee or 0)
    if calc_type == "svy_area_tiered":
        if q <= 0:
            raw = 0.0
        elif q <= 5:
            raw = round(q, 0) * (b if b > 0 else 7030.0)
        elif q <= 20:
            raw = 30350.0 + (q - 5.0) * 4450.0
        elif q <= 50:
            raw = 97100.0 + (q - 20.0) * 3035.0
        elif q <= 100:
            raw = 188150.0 + (q - 50.0) * 1520.0
        else:
            raw = 264150.0 + (q - 100.0) * 760.0
        return round(raw, 2)
    elif calc_type == "building_pct":
        # quantity = construction value, unit_price = design fee % (e.g. 5.5 -> 5.5%)
        return round(q * (p / 100.0), 2)
    else:
        return round(q * p + b, 2)


def calculate_boq_item_total(quantity, unit_price, inhouse_factor=1.0, base_fee=0.0, calc_type="standard"):
    f = float(inhouse_factor if inhouse_factor is not None else 1.0)
    raw = calculate_boq_item_raw(quantity, unit_price, base_fee, calc_type)
    return round(raw * f, 2)


def apply_dsn_discount(ih_subtotal, work_group, discount_type="pct", discount_value=0.0):
    """Apply RO-level DSN discount (pct or amount) to an Inhouse subtotal.
    Returns (net_value, discount_amount, normalized_type, normalized_value)."""
    sub = max(0.0, float(ih_subtotal or 0.0))
    wg = (work_group or "").strip().upper()
    if wg != "DSN":
        return round(sub, 2), 0.0, "pct", 0.0
    dtype = "amount" if str(discount_type or "").strip().lower() == "amount" else "pct"
    dval = max(0.0, float(discount_value or 0.0))
    if dtype == "pct":
        dval = min(100.0, dval)
        disc_amt = round(sub * (dval / 100.0), 2)
    else:
        disc_amt = round(min(sub, dval), 2)
    net_val = round(max(0.0, sub - disc_amt), 2)
    return net_val, disc_amt, dtype, round(dval, 4)


def seed_default_unit_rates(conn=None):
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    existing = cur.execute("SELECT COUNT(*) FROM unit_rates").fetchone()[0]
    if existing > 0:
        if close_after:
            conn.close()
        return

    rates = [
        # DSN - ออกแบบ (inhouse_factor = 0.60 โดยมาตรฐาน หรือ 0.80 บางรายการ)
        ("DSN", "สะพานและทางแยกต่างระดับ 1-2 ช่องจราจร", "ออกแบบสะพาน Geo. เชิงหลักการ (หลังหักสำรวจ 10%)", "ม.", 460.0, 0.60, 0.0, "standard", 10),
        ("DSN", "สะพานและทางแยกต่างระดับ 1-2 ช่องจราจร", "ออกแบบสะพาน Geo. เบื้องต้น (หลังหักสำรวจ 10%)", "ม.", 910.0, 0.60, 0.0, "standard", 11),
        ("DSN", "สะพานและทางแยกต่างระดับ 1-2 ช่องจราจร", "ออกแบบสะพาน Str. เบื้องต้น", "ม.", 2090.0, 0.60, 0.0, "standard", 12),
        ("DSN", "สะพานและทางแยกต่างระดับ 1-2 ช่องจราจร", "ออกแบบสะพาน รายละเอียด (หลังหักสำรวจ 10%)", "ม.", 6980.0, 0.60, 0.0, "standard", 13),
        ("DSN", "สะพานและทางแยกต่างระดับ 4 ช่องจราจรขึ้นไป", "ออกแบบสะพาน Geo. เบื้องต้น", "ม.", 1011.76, 0.60, 0.0, "standard", 14),
        ("DSN", "สะพานและทางแยกต่างระดับ 4 ช่องจราจรขึ้นไป", "ออกแบบสะพาน Str. เบื้องต้น", "ม.", 3035.29, 0.60, 0.0, "standard", 15),
        ("DSN", "สะพานและทางแยกต่างระดับ 4 ช่องจราจรขึ้นไป", "ออกแบบสะพาน รายละเอียด", "ม.", 7747.98, 0.60, 0.0, "standard", 16),
        ("DSN", "ถนน 2-6 ช่องจราจร", "ออกแบบถนน เชิงหลักการ (หลังหักสำรวจ 10%)", "กม.", 151570.0, 0.60, 0.0, "standard", 20),
        ("DSN", "ถนน 2-6 ช่องจราจร", "ออกแบบถนน เบื้องต้น (หลังหักสำรวจ 10%)", "กม.", 303130.0, 0.60, 0.0, "standard", 21),
        ("DSN", "ถนน 2-6 ช่องจราจร", "ออกแบบถนน รายละเอียด (หลังหักสำรวจ 10%)", "กม.", 757830.0, 0.60, 0.0, "standard", 22),
        ("DSN", "ถนนและภูมิทัศน์", "ออกแบบปรับปรุงภูมิทัศน์", "กม.", 45500.0, 0.60, 0.0, "standard", 23),
        ("DSN", "สะพานลอยคนเดินข้าม", "สะพานลอยคนเดินข้าม เชิงหลักการ (หลังหักสำรวจ 10%)", "ม.", 310.0, 0.60, 0.0, "standard", 24),
        ("DSN", "สะพานลอยคนเดินข้าม", "สะพานลอยคนเดินข้าม เบื้องต้น (หลังหักสำรวจ 10%)", "ม.", 770.0, 0.60, 0.0, "standard", 25),
        ("DSN", "สะพานลอยคนเดินข้าม", "สะพานลอยคนเดินข้าม รายละเอียด (หลังหักสำรวจ 10%)", "ม.", 3830.0, 0.60, 0.0, "standard", 26),
        ("DSN", "ระบบระบายน้ำและอื่นๆ", "ค่าออกแบบระบบระบายน้ำ", "กม.", 253575.0, 0.60, 0.0, "standard", 26),
        ("DSN", "งานระบบอาคารและอื่นๆ", "Man Charge ด้านออกแบบ", "คน-วัน", 6736.22, 0.60, 0.0, "standard", 27),
        ("DSN", "ศึกษาและวิเคราะห์", "ศึกษาความเหมาะสมโครงการ", "ทางเลือก", 168410.0, 0.60, 0.0, "standard", 27),
        ("DSN", "งานระบบอาคารและอื่นๆ", "ออกแบบงานระบบภายในอาคาร (% ค่าก่อสร้าง)", "บาท (ค่าก่อสร้าง)", 2.5, 0.60, 0.0, "building_pct", 28),
        ("DSN", "งานระบบอาคารและอื่นๆ", "มูลค่างานออกแบบประเมินเหมาจ่าย (ระบุยอดเอง)", "งาน", 100000.0, 0.60, 0.0, "standard", 29),

        # SVY - สำรวจ
        ("SVY", "สำรวจภูมิประเทศ", "สำรวจพื้นที่ภูมิประเทศ (คิดแบบขั้นบันไดตามไร่)", "ไร่", 880.0, 1.0, 7030.0, "svy_area_tiered", 30),
        ("SVY", "สำรวจภูมิประเทศ", "สำรวจความยาวถนน เขตทาง > 40 ม.", "กม.", 134720.0, 1.0, 0.0, "standard", 31),
        ("SVY", "สำรวจภูมิประเทศ", "สำรวจความยาวถนน เขตทาง 20-40 ม.", "กม.", 107780.0, 1.0, 0.0, "standard", 32),
        ("SVY", "สำรวจภูมิประเทศ", "สำรวจความยาวถนน เขตทาง < 20 ม.", "กม.", 80830.0, 1.0, 0.0, "standard", 33),
        ("SVY", "สำรวจอื่นๆ", "สำรวจระดับ - รูปตัด (Profile / Cross-section)", "กม.", 60040.0, 1.0, 0.0, "standard", 34),
        ("SVY", "สำรวจอื่นๆ", "จัดทำหมุดควบคุม Ground Control", "จุด", 5130.0, 1.0, 0.0, "standard", 35),
        ("SVY", "สำรวจอื่นๆ", "Man Charge สำรวจภาคสนาม", "Party-วัน", 990.0, 1.0, 0.0, "standard", 36),
        ("SVY", "สำรวจอื่นๆ", "Man Charge ปูระวาง/ประมวลผลสำรวจ", "คน-วัน", 6736.22, 1.0, 0.0, "standard", 37),

        # DWG - เขียนแบบ
        ("DWG", "เขียนแบบ", "เขียนแบบรายละเอียด/แผนที่ภูมิประเทศ", "แผ่น", 2640.0, 1.0, 0.0, "standard", 40),
        ("DWG", "พิมพ์แบบกระดาษขาว", "พิมพ์แบบกระดาษขาว A0", "แผ่น", 880.0, 1.0, 0.0, "standard", 41),
        ("DWG", "พิมพ์แบบกระดาษขาว", "พิมพ์แบบกระดาษขาว A1", "แผ่น", 520.0, 1.0, 0.0, "standard", 42),
        ("DWG", "พิมพ์แบบกระดาษขาว", "พิมพ์แบบกระดาษขาว A2", "แผ่น", 290.0, 1.0, 0.0, "standard", 43),
        ("DWG", "พิมพ์แบบกระดาษขาว", "พิมพ์แบบกระดาษขาว A3", "แผ่น", 110.0, 1.0, 0.0, "standard", 44),
        ("DWG", "พิมพ์แบบกระดาษขาว", "พิมพ์แบบกระดาษขาว A4", "แผ่น", 60.0, 1.0, 0.0, "standard", 45),
        ("DWG", "พิมพ์แบบกระดาษไข", "พิมพ์แบบกระดาษไข A1", "แผ่น", 1030.0, 1.0, 0.0, "standard", 46),
        ("DWG", "พิมพ์แบบกระดาษไข", "พิมพ์แบบกระดาษไข A2", "แผ่น", 520.0, 1.0, 0.0, "standard", 47),
        ("DWG", "พิมพ์แบบกระดาษไข", "พิมพ์แบบกระดาษไข A3", "แผ่น", 170.0, 1.0, 0.0, "standard", 48),
        ("DWG", "งานสนับสนุนเขียนแบบ", "ปูระวาง", "ระวาง", 3370.0, 1.0, 0.0, "standard", 49),
        ("DWG", "งานสนับสนุนเขียนแบบ", "Man Charge ด้านเขียนแบบ", "คน-วัน", 6740.0, 1.0, 0.0, "standard", 50),

        # MMP - การจัดการ แผนที่ ภาพถ่ายทางอากาศ
        ("MMP", "จัดทำแผนที่และภาพถ่าย", "จัดทำแผนที่/ภาพถ่าย/Retouch/Perspective", "แผ่น", 2635.91, 1.0, 0.0, "standard", 60),
        ("MMP", "พิมพ์เอกสาร/แผนที่ กระดาษขาว", "พิมพ์กระดาษขาว A0", "แผ่น", 880.0, 1.0, 0.0, "standard", 61),
        ("MMP", "พิมพ์เอกสาร/แผนที่ กระดาษขาว", "พิมพ์กระดาษขาว A1", "แผ่น", 520.0, 1.0, 0.0, "standard", 62),
        ("MMP", "พิมพ์เอกสาร/แผนที่ กระดาษขาว", "พิมพ์กระดาษขาว A2", "แผ่น", 290.0, 1.0, 0.0, "standard", 63),
        ("MMP", "พิมพ์เอกสาร/แผนที่ กระดาษขาว", "พิมพ์กระดาษขาว A3", "แผ่น", 110.0, 1.0, 0.0, "standard", 64),
        ("MMP", "พิมพ์เอกสาร/แผนที่ กระดาษขาว", "พิมพ์กระดาษขาว A4", "แผ่น", 60.0, 1.0, 0.0, "standard", 65),
        ("MMP", "ถ่ายเอกสารและสแกน", "ถ่ายเอกสาร A3", "แผ่น", 9.32, 1.0, 0.0, "standard", 66),
        ("MMP", "ถ่ายเอกสารและสแกน", "ถ่ายเอกสาร A4", "แผ่น", 6.0, 1.0, 0.0, "standard", 67),
        ("MMP", "ถ่ายเอกสารและสแกน", "สแกนเอกสาร A4", "หน้า", 60.0, 1.0, 0.0, "standard", 68),
        ("MMP", "งานสนับสนุนการจัดการ", "ปูระวาง", "ระวาง", 3370.0, 1.0, 0.0, "standard", 69),
        ("MMP", "งานสนับสนุนการจัดการ", "Man Charge ด้านการจัดการ/โปรแกรม/นำเสนอ", "คน-วัน", 6740.0, 1.0, 0.0, "standard", 70),
    ]
    cur.executemany("""
        INSERT INTO unit_rates (work_group, category, item_name, unit, unit_price, inhouse_factor, base_fee, calc_type, sort_order)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, rates)
    conn.commit()
    if close_after:
        conn.close()


def compose_member_full_name(prefix, first_name, last_name, full_name=""):
    """Build a Thai display name from prefix, first name, and last name unless already provided."""
    explicit = (full_name or "").strip()
    if explicit:
        return explicit
    pfx = (prefix or "").strip()
    fname = (first_name or "").strip()
    lname = (last_name or "").strip()
    given = f"{pfx}{fname}".strip()
    if given and lname:
        return f"{given} {lname}"
    return given or lname


def seed_default_committees(conn=None):
    """Seed the current BMA inspection committee order for IH-28 if none exist yet."""
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    proj = cur.execute("SELECT id FROM projects WHERE code = 'IH-28'").fetchone()
    if not proj:
        if close_after:
            conn.close()
        return

    existing = cur.execute(
        "SELECT COUNT(*) FROM committee_orders WHERE project_id = ?",
        (proj["id"],),
    ).fetchone()[0]
    if existing > 0:
        if close_after:
            conn.close()
        return

    cur.execute("""
        INSERT INTO committee_orders (
            project_id, order_no, order_date, order_title, order_subject,
            duties, signer_name, signer_position, effective_from_period, is_active, note
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        proj["id"],
        "คำสั่ง กรุงเทพมหานคร ที่ ๑๑๖/๒๕๖๙",
        "2026-11-06",
        "ชุดที่ 1 (คำสั่งแต่งตั้งคณะกรรมการตรวจรับชุดปัจจุบัน)",
        "แต่งตั้ง คณะกรรมการตรวจรับพัสดุในงานจ้างที่ปรึกษา สำหรับการจ้างที่ปรึกษาเพื่อสำรวจ ออกแบบ ศึกษารายละเอียดเบื้องต้น ประเมินราคาความเหมาะสม และดำเนินการด้านสาธารณูปโภค โดยวิธีคัดเลือก",
        "ทำการตรวจรับงานจ้างให้เป็นไปตามเงื่อนไขของสัญญาหรือข้อตกลงนั้น และให้รายงานผลการตรวจรับภายใน ๓ วันทำการนับแต่วันตรวจรับเสร็จ",
        "นายประสิทธิ์ สถาปนฤทธิ์",
        "รองผู้อำนวยการสำนักการโยธา ปฏิบัติราชการแทนผู้ว่าราชการกรุงเทพมหานคร",
        1,
        1,
        "นำเข้าจากคำสั่งแต่งตั้งคณะกรรมการตรวจรับพัสดุฯ ชุดปัจจุบัน (สามารถแก้ไขเลขคำสั่งหรือวันที่ได้)",
    ))
    order_id = cur.lastrowid

    default_members = [
        (1, "นาย", "ประสิทธิ์", "สถาปนฤทธิ์", "นายประสิทธิ์ สถาปนฤทธิ์", "รองผู้อำนวยการสำนักการโยธา", "สำนักการโยธา", "ประธานกรรมการฯ"),
        (2, "นางสาว", "หรรษา", "อมาตยกุล", "นางสาวหรรษา อมาตยกุล", "ผู้อำนวยการสำนักงานวิศวกรรมทาง", "สำนักการโยธา", "กรรมการ"),
        (3, "นาย", "วิชัย", "กังวานศุภมงคล", "นายวิชัย กังวานศุภมงคล", "ผู้อำนวยการส่วนวิศวกรรมทาง ๑", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (4, "นาย", "ธนู", "ธาระเขตต์", "นายธนู ธาระเขตต์", "ผู้อำนวยการส่วนออกแบบ ๒", "สำนักงานออกแบบ สำนักการโยธา", "กรรมการ"),
        (5, "นาย", "ณรงค์รัฐ", "โมกขะสมิต", "นายณรงค์รัฐ โมกขะสมิต", "หัวหน้ากลุ่มงานวิศวกรรมทาง ส่วนวิศวกรรมทาง ๒", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (6, "นางสาว", "กุสุมา", "เกิดกุล", "นางสาวกุสุมา เกิดกุล", "นักจัดการงานทั่วไปชำนาญการพิเศษ หัวหน้าฝ่ายบริหารงานทั่วไป", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
    ]
    for sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role in default_members:
        c_row = cur.execute(
            "SELECT id FROM contacts WHERE TRIM(first_name) = ? AND TRIM(last_name) = ? LIMIT 1",
            (fname, lname),
        ).fetchone()
        contact_id = c_row["id"] if c_row else None
        cur.execute("""
            INSERT INTO committee_members (
                committee_order_id, contact_id, sort_order, prefix, first_name, last_name,
                full_name, position_text, agency_text, role, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '')
        """, (order_id, contact_id, sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role))

    conn.commit()
    if close_after:
        conn.close()


def get_committee_order_detail(conn, order_id):
    """Fetch a single committee order along with its project metadata and ordered members."""
    row = conn.execute("""
        SELECT co.*, p.code AS project_code, p.name AS project_name
        FROM committee_orders co
        JOIN projects p ON p.id = co.project_id
        WHERE co.id = ?
    """, (order_id,)).fetchone()
    if not row:
        return None
    detail = dict(row)
    detail["order_date_thai"] = format_thai_full_date(row["order_date"]) if row["order_date"] else "-"
    members = conn.execute("""
        SELECT * FROM committee_members
        WHERE committee_order_id = ?
        ORDER BY sort_order ASC, id ASC
    """, (order_id,)).fetchall()
    detail["members"] = [dict(m) for m in members]
    return detail


def get_committee_for_period(conn, project_id, period_no):
    """Resolve the active committee order effective for the given project and period_no."""
    row = conn.execute("""
        SELECT id FROM committee_orders
        WHERE project_id = ? AND is_active = 1 AND effective_from_period <= ?
        ORDER BY effective_from_period DESC, id DESC
        LIMIT 1
    """, (project_id, int(period_no))).fetchone()
    if not row:
        row = conn.execute("""
            SELECT id FROM committee_orders
            WHERE project_id = ? AND is_active = 1
            ORDER BY effective_from_period ASC, id ASC
            LIMIT 1
        """, (project_id,)).fetchone()
    if not row:
        return None
    return get_committee_order_detail(conn, row["id"])


def ensure_dsn_unit_rates(conn=None):
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    extras = [
        ("DSN", "ระบบระบายน้ำและอื่นๆ", "ค่าออกแบบระบบระบายน้ำ", "กม.", 253575.0, 0.60, 0.0, "standard", 26),
        ("DSN", "งานระบบอาคารและอื่นๆ", "Man Charge ด้านออกแบบ", "คน-วัน", 6736.22, 0.60, 0.0, "standard", 27),
    ]
    inserted = False
    for row in extras:
        exists = cur.execute(
            "SELECT id FROM unit_rates WHERE work_group = ? AND item_name = ?",
            (row[0], row[2]),
        ).fetchone()
        if not exists:
            cur.execute("""
                INSERT INTO unit_rates (work_group, category, item_name, unit, unit_price, inhouse_factor, base_fee, calc_type, sort_order)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, row)
            inserted = True
    if inserted:
        conn.commit()
    if close_after:
        conn.close()


def compose_member_full_name(prefix, first_name, last_name, full_name=""):
    """Build a Thai display name from prefix, first name, and last name unless already provided."""
    explicit = (full_name or "").strip()
    if explicit:
        return explicit
    pfx = (prefix or "").strip()
    fname = (first_name or "").strip()
    lname = (last_name or "").strip()
    given = f"{pfx}{fname}".strip()
    if given and lname:
        return f"{given} {lname}"
    return given or lname


def seed_default_committees(conn=None):
    """Seed the current BMA inspection committee order for IH-28 if none exist yet."""
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    proj = cur.execute("SELECT id FROM projects WHERE code = 'IH-28'").fetchone()
    if not proj:
        if close_after:
            conn.close()
        return

    existing = cur.execute(
        "SELECT COUNT(*) FROM committee_orders WHERE project_id = ?",
        (proj["id"],),
    ).fetchone()[0]
    if existing > 0:
        if close_after:
            conn.close()
        return

    cur.execute("""
        INSERT INTO committee_orders (
            project_id, order_no, order_date, order_title, order_subject,
            duties, signer_name, signer_position, effective_from_period, is_active, note
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        proj["id"],
        "คำสั่ง กรุงเทพมหานคร ที่ ๑๑๖/๒๕๖๙",
        "2026-11-06",
        "ชุดที่ 1 (คำสั่งแต่งตั้งคณะกรรมการตรวจรับชุดปัจจุบัน)",
        "แต่งตั้ง คณะกรรมการตรวจรับพัสดุในงานจ้างที่ปรึกษา สำหรับการจ้างที่ปรึกษาเพื่อสำรวจ ออกแบบ ศึกษารายละเอียดเบื้องต้น ประเมินราคาความเหมาะสม และดำเนินการด้านสาธารณูปโภค โดยวิธีคัดเลือก",
        "ทำการตรวจรับงานจ้างให้เป็นไปตามเงื่อนไขของสัญญาหรือข้อตกลงนั้น และให้รายงานผลการตรวจรับภายใน ๓ วันทำการนับแต่วันตรวจรับเสร็จ",
        "นายประสิทธิ์ สถาปนฤทธิ์",
        "รองผู้อำนวยการสำนักการโยธา ปฏิบัติราชการแทนผู้ว่าราชการกรุงเทพมหานคร",
        1,
        1,
        "นำเข้าจากคำสั่งแต่งตั้งคณะกรรมการตรวจรับพัสดุฯ ชุดปัจจุบัน (สามารถแก้ไขเลขคำสั่งหรือวันที่ได้)",
    ))
    order_id = cur.lastrowid

    default_members = [
        (1, "นาย", "ประสิทธิ์", "สถาปนฤทธิ์", "นายประสิทธิ์ สถาปนฤทธิ์", "รองผู้อำนวยการสำนักการโยธา", "สำนักการโยธา", "ประธานกรรมการฯ"),
        (2, "นางสาว", "หรรษา", "อมาตยกุล", "นางสาวหรรษา อมาตยกุล", "ผู้อำนวยการสำนักงานวิศวกรรมทาง", "สำนักการโยธา", "กรรมการ"),
        (3, "นาย", "วิชัย", "กังวานศุภมงคล", "นายวิชัย กังวานศุภมงคล", "ผู้อำนวยการส่วนวิศวกรรมทาง ๑", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (4, "นาย", "ธนู", "ธาระเขตต์", "นายธนู ธาระเขตต์", "ผู้อำนวยการส่วนออกแบบ ๒", "สำนักงานออกแบบ สำนักการโยธา", "กรรมการ"),
        (5, "นาย", "ณรงค์รัฐ", "โมกขะสมิต", "นายณรงค์รัฐ โมกขะสมิต", "หัวหน้ากลุ่มงานวิศวกรรมทาง ส่วนวิศวกรรมทาง ๒", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (6, "นางสาว", "กุสุมา", "เกิดกุล", "นางสาวกุสุมา เกิดกุล", "นักจัดการงานทั่วไปชำนาญการพิเศษ หัวหน้าฝ่ายบริหารงานทั่วไป", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
    ]
    for sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role in default_members:
        c_row = cur.execute(
            "SELECT id FROM contacts WHERE TRIM(first_name) = ? AND TRIM(last_name) = ? LIMIT 1",
            (fname, lname),
        ).fetchone()
        contact_id = c_row["id"] if c_row else None
        cur.execute("""
            INSERT INTO committee_members (
                committee_order_id, contact_id, sort_order, prefix, first_name, last_name,
                full_name, position_text, agency_text, role, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '')
        """, (order_id, contact_id, sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role))

    conn.commit()
    if close_after:
        conn.close()


def get_committee_order_detail(conn, order_id):
    """Fetch a single committee order along with its project metadata and ordered members."""
    row = conn.execute("""
        SELECT co.*, p.code AS project_code, p.name AS project_name
        FROM committee_orders co
        JOIN projects p ON p.id = co.project_id
        WHERE co.id = ?
    """, (order_id,)).fetchone()
    if not row:
        return None
    detail = dict(row)
    detail["order_date_thai"] = format_thai_full_date(row["order_date"]) if row["order_date"] else "-"
    members = conn.execute("""
        SELECT * FROM committee_members
        WHERE committee_order_id = ?
        ORDER BY sort_order ASC, id ASC
    """, (order_id,)).fetchall()
    detail["members"] = [dict(m) for m in members]
    return detail


def get_committee_for_period(conn, project_id, period_no):
    """Resolve the active committee order effective for the given project and period_no."""
    row = conn.execute("""
        SELECT id FROM committee_orders
        WHERE project_id = ? AND is_active = 1 AND effective_from_period <= ?
        ORDER BY effective_from_period DESC, id DESC
        LIMIT 1
    """, (project_id, int(period_no))).fetchone()
    if not row:
        row = conn.execute("""
            SELECT id FROM committee_orders
            WHERE project_id = ? AND is_active = 1
            ORDER BY effective_from_period ASC, id ASC
            LIMIT 1
        """, (project_id,)).fetchone()
    if not row:
        return None
    return get_committee_order_detail(conn, row["id"])


ASSIGNEE_SEPARATOR = ", "


def split_assignees(value):
    """Split a stored assign_to value (comma separated) or list into a clean, de-duplicated list of names."""
    if value is None:
        return []
    items = value if isinstance(value, (list, tuple)) else str(value).split(",")
    result = []
    for it in items:
        nm = str(it or "").strip()
        if nm and nm not in result:
            result.append(nm)
    return result


def join_assignees(value):
    """Normalize list/string of assignees into the stored ', ' separated form."""
    return ASSIGNEE_SEPARATOR.join(split_assignees(value))


def seed_default_assignees(conn=None):
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    existing = cur.execute("SELECT COUNT(*) FROM assignees").fetchone()[0]
    if existing > 0:
        if close_after:
            conn.close()
        return

    rows = cur.execute("""
        SELECT DISTINCT TRIM(assign_to) AS name
        FROM work_orders
        WHERE TRIM(assign_to) != ''
        ORDER BY 1 ASC
    """).fetchall()
    names = []
    for r in rows:
        for nm in split_assignees(r["name"]):
            if nm not in names:
                names.append(nm)
    names.sort()
    if not names:
        names = ["SV Team", "BKR", "พี่หนา", "พี่ลี", "ประชา"]

    for idx, name in enumerate(names):
        cur.execute(
            "INSERT OR IGNORE INTO assignees (name, work_group, note, sort_order) VALUES (?, '', '', ?)",
            (name, idx * 10),
        )
    conn.commit()
    if close_after:
        conn.close()


def compose_member_full_name(prefix, first_name, last_name, full_name=""):
    """Build a Thai display name from prefix, first name, and last name unless already provided."""
    explicit = (full_name or "").strip()
    if explicit:
        return explicit
    pfx = (prefix or "").strip()
    fname = (first_name or "").strip()
    lname = (last_name or "").strip()
    given = f"{pfx}{fname}".strip()
    if given and lname:
        return f"{given} {lname}"
    return given or lname


def seed_default_committees(conn=None):
    """Seed the current BMA inspection committee order for IH-28 if none exist yet."""
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    proj = cur.execute("SELECT id FROM projects WHERE code = 'IH-28'").fetchone()
    if not proj:
        if close_after:
            conn.close()
        return

    existing = cur.execute(
        "SELECT COUNT(*) FROM committee_orders WHERE project_id = ?",
        (proj["id"],),
    ).fetchone()[0]
    if existing > 0:
        if close_after:
            conn.close()
        return

    cur.execute("""
        INSERT INTO committee_orders (
            project_id, order_no, order_date, order_title, order_subject,
            duties, signer_name, signer_position, effective_from_period, is_active, note
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        proj["id"],
        "คำสั่ง กรุงเทพมหานคร ที่ ๑๑๖/๒๕๖๙",
        "2026-11-06",
        "ชุดที่ 1 (คำสั่งแต่งตั้งคณะกรรมการตรวจรับชุดปัจจุบัน)",
        "แต่งตั้ง คณะกรรมการตรวจรับพัสดุในงานจ้างที่ปรึกษา สำหรับการจ้างที่ปรึกษาเพื่อสำรวจ ออกแบบ ศึกษารายละเอียดเบื้องต้น ประเมินราคาความเหมาะสม และดำเนินการด้านสาธารณูปโภค โดยวิธีคัดเลือก",
        "ทำการตรวจรับงานจ้างให้เป็นไปตามเงื่อนไขของสัญญาหรือข้อตกลงนั้น และให้รายงานผลการตรวจรับภายใน ๓ วันทำการนับแต่วันตรวจรับเสร็จ",
        "นายประสิทธิ์ สถาปนฤทธิ์",
        "รองผู้อำนวยการสำนักการโยธา ปฏิบัติราชการแทนผู้ว่าราชการกรุงเทพมหานคร",
        1,
        1,
        "นำเข้าจากคำสั่งแต่งตั้งคณะกรรมการตรวจรับพัสดุฯ ชุดปัจจุบัน (สามารถแก้ไขเลขคำสั่งหรือวันที่ได้)",
    ))
    order_id = cur.lastrowid

    default_members = [
        (1, "นาย", "ประสิทธิ์", "สถาปนฤทธิ์", "นายประสิทธิ์ สถาปนฤทธิ์", "รองผู้อำนวยการสำนักการโยธา", "สำนักการโยธา", "ประธานกรรมการฯ"),
        (2, "นางสาว", "หรรษา", "อมาตยกุล", "นางสาวหรรษา อมาตยกุล", "ผู้อำนวยการสำนักงานวิศวกรรมทาง", "สำนักการโยธา", "กรรมการ"),
        (3, "นาย", "วิชัย", "กังวานศุภมงคล", "นายวิชัย กังวานศุภมงคล", "ผู้อำนวยการส่วนวิศวกรรมทาง ๑", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (4, "นาย", "ธนู", "ธาระเขตต์", "นายธนู ธาระเขตต์", "ผู้อำนวยการส่วนออกแบบ ๒", "สำนักงานออกแบบ สำนักการโยธา", "กรรมการ"),
        (5, "นาย", "ณรงค์รัฐ", "โมกขะสมิต", "นายณรงค์รัฐ โมกขะสมิต", "หัวหน้ากลุ่มงานวิศวกรรมทาง ส่วนวิศวกรรมทาง ๒", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (6, "นางสาว", "กุสุมา", "เกิดกุล", "นางสาวกุสุมา เกิดกุล", "นักจัดการงานทั่วไปชำนาญการพิเศษ หัวหน้าฝ่ายบริหารงานทั่วไป", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
    ]
    for sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role in default_members:
        c_row = cur.execute(
            "SELECT id FROM contacts WHERE TRIM(first_name) = ? AND TRIM(last_name) = ? LIMIT 1",
            (fname, lname),
        ).fetchone()
        contact_id = c_row["id"] if c_row else None
        cur.execute("""
            INSERT INTO committee_members (
                committee_order_id, contact_id, sort_order, prefix, first_name, last_name,
                full_name, position_text, agency_text, role, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '')
        """, (order_id, contact_id, sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role))

    conn.commit()
    if close_after:
        conn.close()


def get_committee_order_detail(conn, order_id):
    """Fetch a single committee order along with its project metadata and ordered members."""
    row = conn.execute("""
        SELECT co.*, p.code AS project_code, p.name AS project_name
        FROM committee_orders co
        JOIN projects p ON p.id = co.project_id
        WHERE co.id = ?
    """, (order_id,)).fetchone()
    if not row:
        return None
    detail = dict(row)
    detail["order_date_thai"] = format_thai_full_date(row["order_date"]) if row["order_date"] else "-"
    members = conn.execute("""
        SELECT * FROM committee_members
        WHERE committee_order_id = ?
        ORDER BY sort_order ASC, id ASC
    """, (order_id,)).fetchall()
    detail["members"] = [dict(m) for m in members]
    return detail


def get_committee_for_period(conn, project_id, period_no):
    """Resolve the active committee order effective for the given project and period_no."""
    row = conn.execute("""
        SELECT id FROM committee_orders
        WHERE project_id = ? AND is_active = 1 AND effective_from_period <= ?
        ORDER BY effective_from_period DESC, id DESC
        LIMIT 1
    """, (project_id, int(period_no))).fetchone()
    if not row:
        row = conn.execute("""
            SELECT id FROM committee_orders
            WHERE project_id = ? AND is_active = 1
            ORDER BY effective_from_period ASC, id ASC
            LIMIT 1
        """, (project_id,)).fetchone()
    if not row:
        return None
    return get_committee_order_detail(conn, row["id"])


def seed_default_work_titles(conn=None):
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    existing = cur.execute("SELECT COUNT(*) FROM work_titles").fetchone()[0]
    if existing > 0:
        if close_after:
            conn.close()
        return

    rows = cur.execute("""
        SELECT TRIM(title) AS title, UPPER(work_group) AS wg, COUNT(*) AS cnt
        FROM work_orders
        WHERE TRIM(title) != ''
          AND UPPER(TRIM(title)) NOT IN ('DSN', 'SVY', 'DWG', 'MMP')
        GROUP BY TRIM(title), UPPER(work_group)
    """).fetchall()

    agg = {}
    for r in rows:
        t = r["title"]
        wg = r["wg"] or ""
        cnt = int(r["cnt"] or 0)
        entry = agg.setdefault(t, {"total": 0, "wgs": set()})
        entry["total"] += cnt
        if wg:
            entry["wgs"].add(wg)

    if agg:
        sorted_titles = sorted(agg.items(), key=lambda kv: (-kv[1]["total"], kv[0]))
        seed_rows = [
            (t, next(iter(info["wgs"])) if len(info["wgs"]) == 1 else "")
            for t, info in sorted_titles
        ]
    else:
        seed_rows = [
            ("สำรวจจัดทำแผนที่ภูมิประเทศ", "SVY"),
            ("ร่วมออกแบบรายละเอียด", "DSN"),
            ("ร่วมออกแบบเบื้องต้น", "DSN"),
            ("ร่วมปรับปรุงแบบรายละเอียด", "DSN"),
            ("จัดทำและพิมพ์แผนที่ภูมิประเทศ", "DWG"),
            ("จัดทำแผนที่", "MMP"),
        ]

    for idx, (title_txt, wg) in enumerate(seed_rows):
        cur.execute(
            "INSERT OR IGNORE INTO work_titles (title, work_group, note, sort_order) VALUES (?, ?, '', ?)",
            (title_txt, wg, idx * 10),
        )
    conn.commit()
    if close_after:
        conn.close()


def compose_member_full_name(prefix, first_name, last_name, full_name=""):
    """Build a Thai display name from prefix, first name, and last name unless already provided."""
    explicit = (full_name or "").strip()
    if explicit:
        return explicit
    pfx = (prefix or "").strip()
    fname = (first_name or "").strip()
    lname = (last_name or "").strip()
    given = f"{pfx}{fname}".strip()
    if given and lname:
        return f"{given} {lname}"
    return given or lname


def seed_default_committees(conn=None):
    """Seed the current BMA inspection committee order for IH-28 if none exist yet."""
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    cur = conn.cursor()
    proj = cur.execute("SELECT id FROM projects WHERE code = 'IH-28'").fetchone()
    if not proj:
        if close_after:
            conn.close()
        return

    existing = cur.execute(
        "SELECT COUNT(*) FROM committee_orders WHERE project_id = ?",
        (proj["id"],),
    ).fetchone()[0]
    if existing > 0:
        if close_after:
            conn.close()
        return

    cur.execute("""
        INSERT INTO committee_orders (
            project_id, order_no, order_date, order_title, order_subject,
            duties, signer_name, signer_position, effective_from_period, is_active, note
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        proj["id"],
        "คำสั่ง กรุงเทพมหานคร ที่ ๑๑๖/๒๕๖๙",
        "2026-11-06",
        "ชุดที่ 1 (คำสั่งแต่งตั้งคณะกรรมการตรวจรับชุดปัจจุบัน)",
        "แต่งตั้ง คณะกรรมการตรวจรับพัสดุในงานจ้างที่ปรึกษา สำหรับการจ้างที่ปรึกษาเพื่อสำรวจ ออกแบบ ศึกษารายละเอียดเบื้องต้น ประเมินราคาความเหมาะสม และดำเนินการด้านสาธารณูปโภค โดยวิธีคัดเลือก",
        "ทำการตรวจรับงานจ้างให้เป็นไปตามเงื่อนไขของสัญญาหรือข้อตกลงนั้น และให้รายงานผลการตรวจรับภายใน ๓ วันทำการนับแต่วันตรวจรับเสร็จ",
        "นายประสิทธิ์ สถาปนฤทธิ์",
        "รองผู้อำนวยการสำนักการโยธา ปฏิบัติราชการแทนผู้ว่าราชการกรุงเทพมหานคร",
        1,
        1,
        "นำเข้าจากคำสั่งแต่งตั้งคณะกรรมการตรวจรับพัสดุฯ ชุดปัจจุบัน (สามารถแก้ไขเลขคำสั่งหรือวันที่ได้)",
    ))
    order_id = cur.lastrowid

    default_members = [
        (1, "นาย", "ประสิทธิ์", "สถาปนฤทธิ์", "นายประสิทธิ์ สถาปนฤทธิ์", "รองผู้อำนวยการสำนักการโยธา", "สำนักการโยธา", "ประธานกรรมการฯ"),
        (2, "นางสาว", "หรรษา", "อมาตยกุล", "นางสาวหรรษา อมาตยกุล", "ผู้อำนวยการสำนักงานวิศวกรรมทาง", "สำนักการโยธา", "กรรมการ"),
        (3, "นาย", "วิชัย", "กังวานศุภมงคล", "นายวิชัย กังวานศุภมงคล", "ผู้อำนวยการส่วนวิศวกรรมทาง ๑", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (4, "นาย", "ธนู", "ธาระเขตต์", "นายธนู ธาระเขตต์", "ผู้อำนวยการส่วนออกแบบ ๒", "สำนักงานออกแบบ สำนักการโยธา", "กรรมการ"),
        (5, "นาย", "ณรงค์รัฐ", "โมกขะสมิต", "นายณรงค์รัฐ โมกขะสมิต", "หัวหน้ากลุ่มงานวิศวกรรมทาง ส่วนวิศวกรรมทาง ๒", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
        (6, "นางสาว", "กุสุมา", "เกิดกุล", "นางสาวกุสุมา เกิดกุล", "นักจัดการงานทั่วไปชำนาญการพิเศษ หัวหน้าฝ่ายบริหารงานทั่วไป", "สำนักงานวิศวกรรมทาง สำนักการโยธา", "กรรมการ"),
    ]
    for sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role in default_members:
        c_row = cur.execute(
            "SELECT id FROM contacts WHERE TRIM(first_name) = ? AND TRIM(last_name) = ? LIMIT 1",
            (fname, lname),
        ).fetchone()
        contact_id = c_row["id"] if c_row else None
        cur.execute("""
            INSERT INTO committee_members (
                committee_order_id, contact_id, sort_order, prefix, first_name, last_name,
                full_name, position_text, agency_text, role, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '')
        """, (order_id, contact_id, sort_order, pfx, fname, lname, full_nm, pos_txt, ag_txt, role))

    conn.commit()
    if close_after:
        conn.close()


def get_committee_order_detail(conn, order_id):
    """Fetch a single committee order along with its project metadata and ordered members."""
    row = conn.execute("""
        SELECT co.*, p.code AS project_code, p.name AS project_name
        FROM committee_orders co
        JOIN projects p ON p.id = co.project_id
        WHERE co.id = ?
    """, (order_id,)).fetchone()
    if not row:
        return None
    detail = dict(row)
    detail["order_date_thai"] = format_thai_full_date(row["order_date"]) if row["order_date"] else "-"
    members = conn.execute("""
        SELECT * FROM committee_members
        WHERE committee_order_id = ?
        ORDER BY sort_order ASC, id ASC
    """, (order_id,)).fetchall()
    detail["members"] = [dict(m) for m in members]
    return detail


def get_committee_for_period(conn, project_id, period_no):
    """Resolve the active committee order effective for the given project and period_no."""
    row = conn.execute("""
        SELECT id FROM committee_orders
        WHERE project_id = ? AND is_active = 1 AND effective_from_period <= ?
        ORDER BY effective_from_period DESC, id DESC
        LIMIT 1
    """, (project_id, int(period_no))).fetchone()
    if not row:
        row = conn.execute("""
            SELECT id FROM committee_orders
            WHERE project_id = ? AND is_active = 1
            ORDER BY effective_from_period ASC, id ASC
            LIMIT 1
        """, (project_id,)).fetchone()
    if not row:
        return None
    return get_committee_order_detail(conn, row["id"])


def format_thai_short_date(date_str):
    if not date_str:
        return "-"
    try:
        dt = datetime.strptime(date_str[:10], "%Y-%m-%d")
        thai_yr = (dt.year + 543) % 100
        return f"{dt.day} {THAI_MONTHS_SHORT[dt.month]} {thai_yr:02d}"
    except Exception:
        return date_str


def format_thai_full_date(date_str):
    if not date_str:
        return "-"
    try:
        dt = datetime.strptime(date_str[:10], "%Y-%m-%d")
        thai_yr = dt.year + 543
        return f"{dt.day} {THAI_MONTHS_FULL[dt.month]} {thai_yr}"
    except Exception:
        return date_str


def build_date_range_long(start_date, end_date):
    return f"ระหว่างวันที่ {format_thai_full_date(start_date)} – วันที่ {format_thai_full_date(end_date)}"


def build_date_range_short(start_date, end_date):
    return f"{format_thai_short_date(start_date)} - {format_thai_short_date(end_date)}"


def normalize_agency(code):
    if not code:
        return "สวก."
    c = str(code).strip()
    if not c.endswith(".") and c + "." in AGENCY_FULL_NAMES:
        c = c + "."
    return c


def get_agency_full_name(code):
    c = normalize_agency(code)
    return AGENCY_FULL_NAMES.get(c, c)


def get_period_context(conn, period_id):
    cur = conn.cursor()
    period = cur.execute("SELECT * FROM periods WHERE id = ?", (period_id,)).fetchone()
    if not period:
        raise ValueError(f"Period {period_id} not found")
    project = cur.execute("SELECT * FROM projects WHERE id = ?", (period["project_id"],)).fetchone()
    all_periods = cur.execute(
        "SELECT * FROM periods WHERE project_id = ? ORDER BY period_no ASC",
        (project["id"],),
    ).fetchall()

    work_orders = cur.execute(
        "SELECT * FROM work_orders WHERE project_id = ? ORDER BY ro_number ASC",
        (project["id"],),
    ).fetchall()

    # Load all claims for this project up to this period_no
    claims_rows = cur.execute("""
        SELECT pc.*, p.period_no
        FROM period_claims pc
        JOIN periods p ON p.id = pc.period_id
        WHERE p.project_id = ? AND p.period_no <= ?
    """, (project["id"], period["period_no"])).fetchall()

    # Map (work_order_id, period_no) -> row
    claim_map = {}
    for c in claims_rows:
        claim_map[(c["work_order_id"], c["period_no"])] = dict(c)

    # Contacts map for coordinator details
    contacts_rows = cur.execute("SELECT * FROM contacts").fetchall()
    contact_by_name = {c["display_name"].strip(): dict(c) for c in contacts_rows}

    # Preload raw (100%) and Inhouse BOQ totals per work_order_id
    boq_rows = cur.execute("""
        SELECT b.work_order_id, b.quantity, b.unit_price, b.base_fee, b.calc_type, b.total_amount
        FROM ro_boq_items b
        JOIN work_orders w ON w.id = b.work_order_id
        WHERE w.project_id = ?
    """, (project["id"],)).fetchall()
    raw_boq_map = {}
    ih_boq_map = {}
    for br in boq_rows:
        raw_val = calculate_boq_item_raw(br["quantity"], br["unit_price"], br["base_fee"], br["calc_type"])
        raw_boq_map[br["work_order_id"]] = raw_boq_map.get(br["work_order_id"], 0.0) + raw_val
        ih_boq_map[br["work_order_id"]] = ih_boq_map.get(br["work_order_id"], 0.0) + float(br["total_amount"] or 0.0)

    # Build period-level summary for all periods <= current period_no
    # Value per period & cumulative per work_group
    period_summaries = []
    cum_val_by_group = {g: 0.0 for g in GROUP_ORDER}
    cum_cnt_by_group = {g: 0 for g in GROUP_ORDER}

    # Also build simulator items for the selected period
    simulator_items = []

    pno = period["period_no"]
    for p in all_periods:
        pn = p["period_no"]
        p_val_by_group = {g: 0.0 for g in GROUP_ORDER}
        p_new_count = 0
        p_new_done = 0
        for wo in work_orders:
            wo_id = wo["id"]
            wg = wo["work_group"].upper()
            if wg not in p_val_by_group:
                wg = "MMP"
            c_row = claim_map.get((wo_id, pn))
            c_val = float(c_row["claimed_value"]) if c_row else 0.0
            p_val_by_group[wg] += c_val
            if wo["created_period_no"] == pn:
                p_new_count += 1
                cum_cnt_by_group[wg] += 1
            if pn <= pno:
                cum_val_by_group[wg] += c_val
        p_total = sum(p_val_by_group.values())
        period_summaries.append({
            "period_id": p["id"],
            "period_no": pn,
            "month_label": p["month_label"],
            "date_range_text": p["date_range_text"],
            "contract_amount": float(p["contract_amount"]),
            "target_amount": float(p["target_amount"]),
            "achieved_value": round(p_total, 2),
            "by_group": {g: round(p_val_by_group[g], 2) for g in GROUP_ORDER},
            "status": p["status"],
        })

    # Recompute exact cumulative values up to selected period_no cleanly
    cum_before_val_by_group = {g: 0.0 for g in GROUP_ORDER}
    this_val_by_group = {g: 0.0 for g in GROUP_ORDER}
    cum_to_this_val_by_group = {g: 0.0 for g in GROUP_ORDER}

    active_ros_this_period = []     # All ROs created in or before pno that are either created this period, carried over, or have a claim in this period
    new_ros_this_period = []        # created_period_no == pno
    backlog_from_prev = []          # created_period_no < pno and prev_cum_pct < 99.999
    unfinished_end_of_period = []   # cum_pct_to_this < 99.999 (carried to next period)

    for wo in work_orders:
        if wo["created_period_no"] > pno:
            continue
        wo_id = wo["id"]
        wg = wo["work_group"].upper()
        if wg not in GROUP_ORDER:
            wg = "MMP"

        prev_pct = 0.0
        prev_val = 0.0
        for pn in range(1, pno):
            cr = claim_map.get((wo_id, pn))
            if cr:
                prev_pct += float(cr["claimed_pct"])
                prev_val += float(cr["claimed_value"])

        cur_cr = claim_map.get((wo_id, pno))
        cur_pct = float(cur_cr["claimed_pct"]) if cur_cr else 0.0
        cur_val = float(cur_cr["claimed_value"]) if cur_cr else 0.0
        is_deferred = int(cur_cr["is_deferred"]) if cur_cr else 0
        claim_note = cur_cr["note"] if cur_cr else ""

        cum_pct = min(100.0, round(prev_pct + cur_pct, 4))
        cum_val = round(prev_val + cur_val, 2)

        cum_before_val_by_group[wg] += prev_val
        this_val_by_group[wg] += cur_val
        cum_to_this_val_by_group[wg] += cum_val

        is_new = (wo["created_period_no"] == pno)
        was_unfinished = (wo["created_period_no"] < pno and prev_pct < 99.999)
        is_eligible = is_new or was_unfinished or (cur_pct > 0) or is_deferred == 1

        contact_info = contact_by_name.get((wo["contact_name"] or "").strip(), {})
        agency = normalize_agency(wo["agency_code"])

        # Per-period pct array (for Excel "รายการใบสั่งงาน")
        per_period_pcts = {}
        for pn in range(1, project["total_periods"] + 1):
            cr_n = claim_map.get((wo_id, pn))
            per_period_pcts[pn] = float(cr_n["claimed_pct"]) if cr_n else 0.0

        wo_pos = wo["contact_position"] if "contact_position" in wo.keys() and wo["contact_position"] else ""
        est_val = round(float(wo["estimated_value"] or 0), 2)
        stored_raw = round(float(wo["raw_estimated_value"] or 0), 2) if "raw_estimated_value" in wo.keys() else 0.0
        d_type = (wo["discount_type"] or "pct") if "discount_type" in wo.keys() else "pct"
        d_val = float(wo["discount_value"] or 0) if "discount_value" in wo.keys() else 0.0

        if wo_id in raw_boq_map:
            raw_est_val = round(raw_boq_map[wo_id], 2)
        elif stored_raw > 0:
            raw_est_val = stored_raw
        elif wg == "DSN":
            raw_est_val = round(est_val / 0.60, 2)
        else:
            raw_est_val = est_val

        if wo_id in ih_boq_map:
            ih_before_disc = round(ih_boq_map[wo_id], 2)
        elif wg == "DSN":
            ih_before_disc = round(raw_est_val * 0.60, 2)
        else:
            ih_before_disc = est_val

        _, disc_ih_amt, norm_d_type, norm_d_val = apply_dsn_discount(ih_before_disc, wg, d_type, d_val)
        item = {
            "work_order_id": wo_id,
            "ro_number": wo["ro_number"],
            "ro_code": f"RO.{wg}-{wo['ro_number']:03d}",
            "work_group": wg,
            "title": wo["title"] or "",
            "project_name": wo["project_name"] or "",
            "description": wo["description"] or "",
            "request_date": wo["request_date"] or "",
            "request_date_thai": format_thai_short_date(wo["request_date"]),
            "contact_name": wo["contact_name"] or "",
            "contact_position": wo_pos or contact_info.get("position", ""),
            "contact_sub_agency": wo["sub_agency"] or contact_info.get("sub_agency", ""),
            "agency_code": agency,
            "agency_full_name": get_agency_full_name(agency),
            "assign_to": wo["assign_to"] or "",
            "complete_date": wo["complete_date"] or "",
            "complete_date_thai": format_thai_short_date(wo["complete_date"]) if cum_pct >= 99.999 and wo["complete_date"] else ("-" if cum_pct < 99.999 else format_thai_short_date(period["end_date"])),
            "raw_estimated_value": raw_est_val,
            "ih_before_discount": ih_before_disc,
            "discount_type": norm_d_type,
            "discount_value": norm_d_val,
            "discount_amount": disc_ih_amt,
            "estimated_value": est_val,
            "actual_pct": round(float(wo["actual_pct"] or 0), 2),
            "result_summary": wo["result_summary"] or "",
            "created_period_no": wo["created_period_no"],
            "is_new": is_new,
            "was_unfinished": was_unfinished,
            "prev_claimed_pct": round(prev_pct, 2),
            "prev_claimed_value": round(prev_val, 2),
            "claimed_pct": round(cur_pct, 2),
            "claimed_value": round(cur_val, 2),
            "cum_claimed_pct": round(cum_pct, 2),
            "cum_claimed_value": round(cum_val, 2),
            "remaining_pct": round(max(0.0, 100.0 - prev_pct), 2),
            "remaining_value": round(max(0.0, float(wo["estimated_value"] or 0) - cum_val), 2),
            "is_deferred": is_deferred,
            "note": claim_note,
            "per_period_pcts": per_period_pcts,
        }

        if is_eligible:
            simulator_items.append(item)
            active_ros_this_period.append(item)
        if is_new:
            new_ros_this_period.append(item)
        if was_unfinished:
            backlog_from_prev.append(item)
        if cum_pct < 99.999:
            unfinished_end_of_period.append(item)

    # Table 2.1: New work orders in this period grouped by agency x work_group
    agency_order = ["สวก.", "สอบ.", "สกบ.", "กสด.", "สจก.", "กผภ.", "กคส.", "สคอ.", "สก.", "สนย."]
    used_agencies = []
    for ag in agency_order:
        if any(x["agency_code"] == ag for x in new_ros_this_period):
            used_agencies.append(ag)
    # Include any custom agency not in default order
    for x in new_ros_this_period:
        if x["agency_code"] not in used_agencies:
            used_agencies.append(x["agency_code"])
    if not used_agencies:
        used_agencies = ["สวก.", "สอบ.", "สกบ.", "กสด."]

    table_2_1_rows = []
    total_by_wg_t21 = {g: 0 for g in GROUP_ORDER}
    for ag in used_agencies:
        counts = {g: sum(1 for x in new_ros_this_period if x["agency_code"] == ag and x["work_group"] == g) for g in GROUP_ORDER}
        row_total = sum(counts.values())
        for g in GROUP_ORDER:
            total_by_wg_t21[g] += counts[g]
        table_2_1_rows.append({
            "agency_code": ag,
            "agency_full_name": get_agency_full_name(ag),
            "counts": counts,
            "total": row_total,
        })
    grand_total_t21 = sum(total_by_wg_t21.values())
    pct_by_wg_t21 = {
        g: round((total_by_wg_t21[g] / grand_total_t21 * 100.0), 2) if grand_total_t21 > 0 else 0.0
        for g in GROUP_ORDER
    }

    # Table 2.2: New work orders in this period (Total vs In Progress vs Completed)
    table_2_2_rows = []
    for g in GROUP_ORDER:
        items_g = [x for x in new_ros_this_period if x["work_group"] == g]
        tot_g = len(items_g)
        done_g = sum(1 for x in items_g if x["cum_claimed_pct"] >= 99.999)
        inprog_g = tot_g - done_g
        table_2_2_rows.append({
            "work_group": g,
            "label": GROUP_SHORT_LABELS[g],
            "total": tot_g,
            "total_pct": round((tot_g / grand_total_t21 * 100.0), 2) if grand_total_t21 > 0 else 0.0,
            "in_progress": inprog_g,
            "in_progress_pct": round((inprog_g / grand_total_t21 * 100.0), 2) if grand_total_t21 > 0 else 0.0,
            "done": done_g,
            "done_pct": round((done_g / grand_total_t21 * 100.0), 2) if grand_total_t21 > 0 else 0.0,
        })

    # Table 4.1: Monetary Value summary (This period & Cumulative)
    total_this_val = sum(this_val_by_group.values())
    total_prev_val = sum(cum_before_val_by_group.values())
    total_cum_val = sum(cum_to_this_val_by_group.values())

    table_4_1_rows = []
    for g in GROUP_ORDER:
        tv = round(this_val_by_group[g], 2)
        pv = round(cum_before_val_by_group[g], 2)
        cv = round(cum_to_this_val_by_group[g], 2)
        table_4_1_rows.append({
            "work_group": g,
            "label": GROUP_LABELS[g],
            "short_label": GROUP_SHORT_LABELS[g],
            "this_value": tv,
            "this_pct": round((tv / total_this_val * 100.0), 2) if total_this_val > 0 else 0.0,
            "prev_value": pv,
            "cum_value": cv,
            "cum_pct": round((cv / total_cum_val * 100.0), 2) if total_cum_val > 0 else 0.0,
        })

    # Table 4.2: Contract vs Achieved across periods 1..pno
    table_4_2_rows = []
    cum_contract = 0.0
    cum_achieved = 0.0
    for ps in period_summaries:
        if ps["period_no"] > pno:
            break
        cum_contract += ps["contract_amount"]
        cum_achieved += ps["achieved_value"]
        table_4_2_rows.append({
            "period_no": ps["period_no"],
            "month_label": ps["month_label"],
            "contract_amount": round(ps["contract_amount"], 2),
            "cum_contract": round(cum_contract, 2),
            "achieved_value": round(ps["achieved_value"], 2),
            "cum_achieved": round(cum_achieved, 2),
        })

    # Work orders per group in this period for Table 2.3.1 (includes new + backlog worked in this period, or new_ros_this_period + backlog)
    # Wait: let's check both Ch2 (which lists new ROs + active backlog) — in Report 01, all 17 ROs were in ชีต 'งานใหม่'. For subsequent periods, Ch2 Table 2.3.1 lists active ROs of that period. Let's include new + carried-over active ROs in active_ros_this_period, sorted by ro_number!
    ro_by_group = {g: [x for x in active_ros_this_period if x["work_group"] == g] for g in GROUP_ORDER}
    # If all new_ros_this_period exist, keep new_ros_this_period separate as well for Report 2.1 / 2.2
    new_by_group = {g: [x for x in new_ros_this_period if x["work_group"] == g] for g in GROUP_ORDER}

    return {
        "project": dict(project),
        "period": dict(period),
        "all_periods": [dict(p) for p in all_periods],
        "period_summaries": period_summaries,
        "simulator_items": simulator_items,
        "active_ros": active_ros_this_period,
        "new_ros": new_ros_this_period,
        "backlog_from_prev": backlog_from_prev,
        "unfinished_end": unfinished_end_of_period,
        "ro_by_group": ro_by_group,
        "new_by_group": new_by_group,
        "table_2_1": {
            "rows": table_2_1_rows,
            "totals": total_by_wg_t21,
            "grand_total": grand_total_t21,
            "pcts": pct_by_wg_t21,
        },
        "table_2_2": {
            "rows": table_2_2_rows,
            "grand_total": grand_total_t21,
            "total_in_progress": sum(r["in_progress"] for r in table_2_2_rows),
            "total_done": sum(r["done"] for r in table_2_2_rows),
        },
        "table_4_1": {
            "rows": table_4_1_rows,
            "total_this_value": round(total_this_val, 2),
            "total_prev_value": round(total_prev_val, 2),
            "total_cum_value": round(total_cum_val, 2),
            "contract_value": float(project["contract_value"]),
            "cum_contract_pct": round((total_cum_val / float(project["contract_value"]) * 100.0), 2) if float(project["contract_value"]) > 0 else 0.0,
        },
        "table_4_2": table_4_2_rows,
        "date_range_long": build_date_range_long(period["start_date"], period["end_date"]),
        "date_range_short": build_date_range_short(period["start_date"], period["end_date"]),
        "short_no_prefix_range": f"{format_thai_full_date(period['start_date'])} – {format_thai_full_date(period['end_date'])}",
        "committee": get_committee_for_period(conn, project["id"], period["period_no"]),
    }
