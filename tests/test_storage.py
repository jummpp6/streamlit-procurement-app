"""ทดสอบชั้นเก็บข้อมูลแบบ Google Sheets ด้วย Sheet จำลอง (ไม่ต่อ Google จริง)  ต้องมี streamlit"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import pandas as pd

import data_store
import storage


class FakeWS:
    """จำลอง gspread.Worksheet เท่าที่โปรแกรมใช้"""
    def __init__(self, title, values, ws_id):
        self.title, self.id, self.values, self.row_count = title, ws_id, [[str(c) for c in r] for r in values], 1000

    def get_all_values(self):
        return [list(r) for r in self.values]

    def update(self, values=None, range_name=None):
        assert range_name == "A1" and values is not None
        for i, row in enumerate(values):
            row = [str(c) for c in row]
            if i < len(self.values):
                self.values[i] = row
            else:
                self.values.append(row)

    def batch_clear(self, ranges):
        for rng in ranges:
            start = int(rng.split(":")[0][1:])
            self.values = self.values[:start - 1]


class FakeSS:
    def __init__(self, sheets):
        self._n = 0
        self._ws = {}
        for name, values in sheets.items():
            self.add(name, values)

    def add(self, name, values):
        self._n += 1
        self._ws[name] = FakeWS(name, values, self._n)
        return self._ws[name]

    def worksheet(self, name):
        return self._ws[name]

    def worksheets(self):
        return list(self._ws.values())

    def duplicate_sheet(self, source_sheet_id, new_sheet_name=None):
        src = next(w for w in self._ws.values() if w.id == source_sheet_id)
        return self.add(new_sheet_name, src.values)

    def del_worksheet(self, ws):
        self._ws.pop(ws.title)


TEACHERS = [["ลำดับที่", "ชื่อ  -  สกุล", "วิทยฐานะ"], ["1", "นายเอ  ใจดี", "ผู้อำนวยการ คศ.4"], ["2", "นางสาวบี  รักงาน", "ครู คศ.1"],
            ["", "", ""]]
SHOPS = [["shop_name", "address", "phone", "tax_id"], ["บริษัท ก จำกัด", "1 ถนน\nอ.เมือง", "081-1", "165533000070"],
         ["ร้าน ข", "", "", "3110300710694"], ["", "", "", ""]]


def _enable(secrets=None):
    """เปิดโหมด Google Sheets ด้วยค่าลับจำลอง + Sheet จำลอง คืน (Sheet, ตัวคืนค่าเดิม)"""
    base = {"gcp_service_account": {"x": 1}, "spreadsheet_id": "sheet-id"}
    base.update(secrets or {})
    ss = FakeSS({"Teachers": TEACHERS, "Shops": SHOPS})
    saved = (storage.secret, storage._spreadsheet, storage._read_cached)
    storage.secret = lambda name, default=None: base.get(name, default)
    storage._spreadsheet = lambda: ss
    storage._read_cached = lambda name: ss.worksheet(name).get_all_values()
    return ss, saved


def _restore(saved):
    storage.secret, storage._spreadsheet, storage._read_cached = saved


def test_backend_selection_follows_secrets():
    ss, saved = _enable()
    try:
        assert storage.sheets_enabled() and storage.storage_problem() is None and "Google Sheets" in storage.storage_label()
        storage.secret = lambda name, default=None: {"gcp_service_account": {"x": 1}}.get(name, default)   # ลืมใส่ id
        assert not storage.sheets_enabled() and "spreadsheet_id" in storage.storage_problem()
        storage.secret = lambda name, default=None: default                                                # ไม่ตั้งอะไร -> ไฟล์ในเครื่อง
        assert not storage.sheets_enabled() and storage.storage_problem() is None
    finally:
        _restore(saved)


def test_read_teachers_and_shops_from_sheets():
    ss, saved = _enable()
    try:
        options, acad = data_store.load_teacher_data()
        assert options == ["", "นายเอ  ใจดี", "นางสาวบี  รักงาน"] and acad["นายเอ  ใจดี"] == "ผู้อำนวยการ คศ.4"
        shops = data_store.load_shops_data()
        by = shops.set_index("shop_name")
        assert list(shops["shop_name"]) == ["บริษัท ก จำกัด", "ร้าน ข"]            # แถวว่างถูกตัด
        assert by.loc["บริษัท ก จำกัด", "tax_id"] == "0165533000070"             # เติม 0 ที่ Sheet ตัดทิ้ง
        assert by.loc["บริษัท ก จำกัด", "address"] == "1 ถนน อ.เมือง"
    finally:
        _restore(saved)


def test_save_teachers_with_backup_and_prune():
    ss, saved = _enable()
    try:
        before = ss.worksheet("Teachers").get_all_values()
        title = data_store.backup_teachers()
        assert title.startswith("Teachers_backup_") and ss.worksheet(title).get_all_values() == before
        data_store.save_teachers_rows([("นายใหม่  ล่าสุด", "ครู คศ.2")])           # สั้นกว่าเดิม: แถวเก่าที่เหลือต้องถูกล้าง
        assert ss.worksheet("Teachers").get_all_values() == [["ลำดับที่", "ชื่อ  -  สกุล", "วิทยฐานะ"], ["1", "นายใหม่  ล่าสุด", "ครู คศ.2"]]
        assert data_store.load_teacher_data()[0] == ["", "นายใหม่  ล่าสุด"]
        assert ss.worksheet("Shops").get_all_values() == [[str(c) for c in r] for r in SHOPS]   # ชีต Shops ไม่ถูกแตะ
        for i in range(14):                                                        # สำรองหลายครั้ง: เก็บแค่ 10 ชุดล่าสุด
            ss.add(f"Teachers_backup_2020010{i % 10}_0000{i:02d}", before)
        data_store.backup_teachers()
        assert len([w for w in ss.worksheets() if w.title.startswith("Teachers_backup_")]) == storage.BACKUP_KEEP
    finally:
        _restore(saved)


def test_save_shops_overwrites_and_shrinks():
    ss, saved = _enable()
    try:
        df = pd.DataFrame([{"shop_name": "ร้านใหม่", "address": "ที่อยู่", "phone": "081", "tax_id": "0123456789012"}])
        assert data_store.save_shops_data(df)
        assert ss.worksheet("Shops").get_all_values() == [["shop_name", "address", "phone", "tax_id"],
                                                          ["ร้านใหม่", "ที่อยู่", "081", "0123456789012"]]
        assert data_store.upsert_shop("ร้านใหม่", "ที่อยู่ใหม่", "082", "0123456789012")
        assert data_store.shop_details(data_store.load_shops_data(), "ร้านใหม่") == ("ที่อยู่ใหม่", "082", "0123456789012")
    finally:
        _restore(saved)


def test_last_job_is_per_session_when_hosted_and_never_written_to_disk():
    ss, saved = _enable()
    cwd = os.getcwd()
    try:
        with tempfile.TemporaryDirectory() as tmp:
            os.chdir(tmp)
            state = {"purchase_project_name": "โครงการลับ", "purchase_parcel_no": "1-1", "purchase_budget": "100"}
            assert data_store.save_last_job("purchase", state)
            assert not os.path.exists("app_data")                                   # ไม่มีไฟล์ร่วมที่คนอื่นเปิดเห็น
            job = data_store.load_last_job("purchase")
            assert job == {"purchase_project_name": "โครงการลับ", "purchase_budget": "100"}   # เลขพัสดุไม่ถูกคัดลอกข้ามงาน
            assert data_store.last_job_exists("purchase") and not data_store.last_job_exists("hiring")
    finally:
        os.chdir(cwd)
        _restore(saved)


def test_admin_password_check():
    ss, saved = _enable({"admin_password": "รหัส-ลับ 123"})
    try:
        assert storage.admin_required()
        assert storage.check_admin_password("รหัส-ลับ 123")
        assert not storage.check_admin_password("") and not storage.check_admin_password("รหัส-ลับ 124")
    finally:
        _restore(saved)
    ss, saved = _enable()
    try:
        assert not storage.admin_required() and not storage.check_admin_password("")   # ไม่ตั้งรหัส: ห้ามถือว่า "" ผ่าน
    finally:
        _restore(saved)
