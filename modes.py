"""ค่าตั้งต้นของแต่ละประเภทงาน: จัดซื้อ / จัดจ้าง (ฟอร์มเดียวกัน ต่างกันที่ข้อความและค่าเริ่มต้น)"""
from dataclasses import dataclass


@dataclass(frozen=True)
class Mode:
    key: str                 # ใช้เป็นคำนำหน้า key ของ widget ทั้งหมด
    title: str
    action: str              # จัดซื้อ / จัดจ้าง
    vendor: str              # ร้านค้า / ผู้รับจ้าง
    template_dir: str
    zip_prefix: str
    project_label: str
    project_placeholder: str
    budget_label: str
    budget_placeholder: str
    count_label: str
    count_placeholder: str
    example_no: str
    committee_title: str
    committee_buy_title: str
    committee_check_title: str
    order_title: str
    order_date_label: str
    check_title: str
    inspector_single: str    # ตำแหน่งเมื่อมีผู้ตรวจรับคนเดียว
    order_lead_days: int     # วันทำการที่บวกเพิ่มจากวันรายงานผล -> วันที่ใบสั่ง
    has_price: bool          # ตารางรายการมีคอลัมน์ราคา (จัดซื้อ: ออกเอกสารสี่สี+คุณลักษณะ) / ไม่มี (จัดจ้าง: ข้อกำหนด Space อย่างเดียว)
    excel_in_zip: bool       # True = ไฟล์ Excel รวมอยู่ใน zip เดียวกับ Word (จัดจ้าง) / False = ปุ่มดาวน์โหลดแยกในหน้า (จัดซื้อ)
    default_unit: str


PURCHASE = Mode(
    key="purchase",
    title="🛒 ระบบสร้างเอกสารจัดซื้อ",
    action="จัดซื้อ",
    vendor="ร้านค้า",
    template_dir="templates",
    zip_prefix="เอกสารจัดซื้อ",
    project_label="ชื่อโครงการ (ไม่ต้องใส่โครงการนำหน้า)",
    project_placeholder="ตัวอย่าง: จัดซื้อวัสดุฝึกปฏิบัติการช่างยนต์",
    budget_label="จำนวนเงิน / วงเงิน (พิมพ์เฉพาะตัวเลข)",
    budget_placeholder="ตัวอย่าง: 4996",
    count_label="จำนวนรายการทั้งหมด (เช่น 5 รายการ)",
    count_placeholder="ตัวอย่าง: 5 รายการ",
    example_no="960/2569",
    committee_title="👥 2. คำสั่งคณะกรรมการจัดซื้อ / ตรวจรับ",
    committee_buy_title="🛒 คณะกรรมการจัดซื้อ",
    committee_check_title="🔍 คณะกรรมการตรวจรับพัสดุ",
    order_title="📄 4. ใบสั่งซื้อ",
    order_date_label="วันที่ใบสั่งซื้อ",
    check_title="✅ 5. ใบตรวจรับการจัดซื้อ",
    inspector_single="ผู้ตรวจรับพัสดุ",
    order_lead_days=5,
    has_price=True,
    excel_in_zip=False,
    default_unit="รายการ",
)

HIRING = Mode(
    key="hiring",
    title="🔨 ระบบสร้างเอกสารจัดจ้าง",
    action="จัดจ้าง",
    vendor="ผู้รับจ้าง",
    template_dir="templates_hiring",
    zip_prefix="เอกสารจัดจ้าง",
    project_label="ชื่อโครงการ / ชื่องานจ้าง",
    project_placeholder="ตัวอย่าง: จ้างซ่อมแซมเครื่องปรับอากาศ",
    budget_label="จำนวนเงิน / วงเงินที่จะจ้าง (พิมพ์เฉพาะตัวเลข)",
    budget_placeholder="ตัวอย่าง: 15000",
    count_label="จำนวนรายการ / งานทั้งหมด (เช่น 1 งาน)",
    count_placeholder="ตัวอย่าง: 1 งาน",
    example_no="961/2569",
    committee_title="👥 2. คำสั่งคณะกรรมการจัดจ้าง / ตรวจรับ",
    committee_buy_title="🛠️ คณะกรรมการจัดจ้าง",
    committee_check_title="🔍 คณะกรรมการตรวจรับงานจ้าง",
    order_title="📄 4. ใบสั่งจ้าง / ใบข้อตกลงจ้าง",
    order_date_label="วันที่ใบสั่งจ้าง",
    check_title="✅ 5. ใบตรวจรับการจ้าง",
    inspector_single="ผู้ตรวจรับการจ้าง",
    order_lead_days=3,
    has_price=False,
    excel_in_zip=True,
    default_unit="งาน",
)


# หน้า "เฉพาะเอกสารสี่สี / คุณลักษณะ" (ไม่ต้องกรอกชุดจัดซื้อทั้งหมด) ใช้ฟอร์มรายการสินค้าชุดเดียวกับหน้าจัดซื้อ
FOURCOLOR = Mode(
    key="fourcolor",
    title="🎨 เฉพาะเอกสารสี่สี และ รายละเอียดคุณลักษณะ",
    action="จัดซื้อ",
    vendor="ร้านค้า",
    template_dir="templates",
    zip_prefix="เอกสารสี่สี",
    project_label="ชื่อโครงการ (ไม่ต้องใส่โครงการนำหน้า)",
    project_placeholder="ตัวอย่าง: จัดซื้อวัสดุฝึกปฏิบัติการช่างยนต์",
    budget_label="", budget_placeholder="", count_label="", count_placeholder="", example_no="",
    committee_title="", committee_buy_title="", committee_check_title="",
    order_title="", order_date_label="", check_title="",
    inspector_single="ผู้ตรวจรับพัสดุ",
    order_lead_days=5,
    has_price=True,
    excel_in_zip=False,
    default_unit="รายการ",
)
