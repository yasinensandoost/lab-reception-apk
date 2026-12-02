# -*- coding: utf-8 -*-
"""
سامانه هوشمند پذیرش و مدیریت مالی آزمایشگاه چشمه خورشید فارمد
نسخه اندروید (Kivy / Buildozer) - آماده‌ی بیلد APK
"""
import os
import re
import sqlite3
from datetime import datetime
from pathlib import Path

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.textinput import TextInput
from kivy.uix.button import Button
from kivy.uix.checkbox import CheckBox
from kivy.uix.popup import Popup
from kivy.core.window import Window
from kivy.utils import platform
from kivy.metrics import dp

try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


TEMPLATE_NAME = "پذیرش  یاسین.docx"
DB_NAME = "reception_finance.db"
OUTPUT_DIR_NAME = "فایل_های_پذیرش"

PERSIAN_MONTHS = {
    1: "فروردین", 2: "اردیبهشت", 3: "خرداد",
    4: "تیر", 5: "مرداد", 6: "شهریور",
    7: "مهر", 8: "آبان", 9: "آذر",
    10: "دی", 11: "بهمن", 12: "اسفند"
}


def fa(text: str) -> str:
    if not text:
        return ""
    s = str(text)
    try:
        import arabic_reshaper
        from bidi.algorithm import get_display
        return get_display(arabic_reshaper.reshape(s))
    except Exception:
        return s


def gregorian_to_jalali(gy: int, gm: int, gd: int):
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = (
        355666
        + (365 * gy)
        + ((gy2 + 3) // 4)
        - ((gy2 + 99) // 100)
        + ((gy2 + 399) // 400)
        + gd
        + g_d_m[gm - 1]
    )
    jy = -1595 + (33 * (days // 12053))
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365
    if days < 186:
        jm = 1 + (days // 31)
        jd = 1 + (days % 31)
    else:
        jm = 7 + ((days - 186) // 30)
        jd = 1 + ((days - 186) % 30)
    return jy, jm, jd


def get_today_jalali():
    now = datetime.now()
    jy, jm, jd = gregorian_to_jalali(now.year, now.month, now.day)
    return jy, jm, jd, f"{jy:04d}/{jm:02d}/{jd:02d}"


def format_money(amount: float) -> str:
    return f"{int(round(amount)):,}"


def safe_filename(text: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*]+', "_", text.strip())
    return cleaned or "بدون_نام"


def get_storage_dir() -> Path:
    if platform == "android":
        try:
            from android.storage import primary_external_storage_path
            ext_dir = Path(primary_external_storage_path()) / "Download" / "LabReception"
            ext_dir.mkdir(parents=True, exist_ok=True)
            return ext_dir
        except Exception:
            pass
    base = Path.cwd()
    base.mkdir(parents=True, exist_ok=True)
    return base


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_borders(cell, color="94A3B8", sz="6"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)


def format_rtl_paragraph(p, text: str, bold: bool = False, size: int = 12, color_rgb=(15, 23, 42), align=WD_ALIGN_PARAGRAPH.RIGHT):
    p.alignment = align
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:bidi {nsdecls("w")}/>'))
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "B Nazanin"
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    rPr.append(parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="B Nazanin" w:hAnsi="B Nazanin" w:cs="B Nazanin"/>'))
    rPr.append(parse_xml(f'<w:rtl {nsdecls("w")}/>'))
    return run


def generate_reception_docx(template_path: Path, output_path: Path, record: dict) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if not HAS_DOCX:
        txt_fallback = output_path.with_suffix(".txt")
        content = (
            f"شماره پذیرش: RCP-{record['id']:04d}\n"
            f"تاریخ ثبت: {record['jalali_date']}\n"
            f"نام درخواست‌کننده: {record['applicant_name']}\n"
            f"شماره تلفن: {record['phone']}\n"
            f"مبلغ کل: {format_money(record['total_amount'])} ریال\n"
            f"وضعیت پرداخت: {record['payment_status']}\n"
            f"شرح درخواست: {record['description'] or '—'}\n"
        )
        txt_fallback.write_text(content, encoding="utf-8")
        return txt_fallback

    if template_path.exists():
        import shutil
        shutil.copy2(template_path, output_path)
        doc = Document(output_path)
    else:
        doc = Document()

    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_before = Pt(6)
    title_p.paragraph_format.space_after = Pt(10)
    format_rtl_paragraph(
        title_p,
        f"برگه پذیرش و صورت‌حساب خدمات آزمایشگاهی (شماره پیگیری: RCP-{record['id']:04d})",
        bold=True, size=14, color_rgb=(14, 116, 144), align=WD_ALIGN_PARAGRAPH.CENTER
    )

    rows_data = [
        ("شماره پذیرش:", f"RCP-{record['id']:04d}", "تاریخ ثبت (شمسی):", record["jalali_date"]),
        ("نام درخواست‌کننده:", record["applicant_name"], "شماره تلفن تماس:", record["phone"]),
        ("وضعیت مالیات:", record["tax_mode_label"], "درصد مالیات:", f"{record['tax_percent']:g} %"),
        ("هزینه پایه خدمات:", f"{format_money(record['base_cost'])} ریال", "مبلغ مالیات افزوده‌شده:", f"{format_money(record['tax_amount'])} ریال"),
        ("مبلغ کل قابل پرداخت:", f"{format_money(record['total_amount'])} ریال", "وضعیت پرداخت:", record["payment_status"]),
    ]

    table = doc.add_table(rows=len(rows_data), cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table._tbl.tblPr.append(parse_xml(f'<w:bidiVisual {nsdecls("w")}/>'))

    for r_idx, (k1, v1, k2, v2) in enumerate(rows_data):
        row = table.rows[r_idx]
        cells_info = [(k1, True, "E2E8F0"), (v1, False, "FFFFFF"), (k2, True, "E2E8F0"), (v2, False, "FFFFFF")]
        for c_idx, (text_val, is_label, bg_hex) in enumerate(cells_info):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg_hex)
            set_cell_borders(cell, color="94A3B8", sz="6")
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            format_rtl_paragraph(p, str(text_val), bold=is_label or (r_idx == len(rows_data) - 1), size=11)

    desc_hdr = doc.add_paragraph()
    desc_hdr.paragraph_format.space_before = Pt(12)
    desc_hdr.paragraph_format.space_after = Pt(4)
    format_rtl_paragraph(desc_hdr, "شرح درخواست و آزمون‌های درخواستی:", bold=True, size=12)

    desc_tbl = doc.add_table(rows=1, cols=1)
    desc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    desc_tbl._tbl.tblPr.append(parse_xml(f'<w:bidiVisual {nsdecls("w")}/>'))
    d_cell = desc_tbl.rows[0].cells[0]
    set_cell_shading(d_cell, "F8FAFC")
    set_cell_borders(d_cell, color="94A3B8", sz="6")
    dp = d_cell.paragraphs[0]
    format_rtl_paragraph(dp, record["description"] or "—", bold=False, size=11)

    doc.save(output_path)
    return output_path


class ReceptionDB:
    def __init__(self, base_dir: Path):
        self.db_path = base_dir / DB_NAME
        self.init_db()

    def connect(self):
        conn = sqlite3.connect(self.db_path, timeout=30.0)
        conn.row_factory = sqlite3.Row
        return conn

    def init_db(self):
        with self.connect() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS receptions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    applicant_name TEXT NOT NULL,
                    phone TEXT NOT NULL,
                    description TEXT DEFAULT '',
                    tax_exempt INTEGER NOT NULL DEFAULT 1,
                    tax_percent REAL NOT NULL DEFAULT 0,
                    base_cost REAL NOT NULL DEFAULT 0,
                    tax_amount REAL NOT NULL DEFAULT 0,
                    total_amount REAL NOT NULL DEFAULT 0,
                    is_paid INTEGER NOT NULL DEFAULT 0,
                    jalali_date TEXT NOT NULL,
                    jalali_year INTEGER NOT NULL,
                    jalali_month INTEGER NOT NULL,
                    jalali_day INTEGER NOT NULL,
                    gregorian_date TEXT NOT NULL,
                    docx_path TEXT DEFAULT '',
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP
                )
            """)

    def insert_reception(self, data: dict) -> int:
        with self.connect() as conn:
            cur = conn.execute("""
                INSERT INTO receptions (
                    applicant_name, phone, description, tax_exempt, tax_percent,
                    base_cost, tax_amount, total_amount, is_paid,
                    jalali_date, jalali_year, jalali_month, jalali_day,
                    gregorian_date, docx_path
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                data["applicant_name"], data["phone"], data["description"],
                1 if data["tax_exempt"] else 0, data["tax_percent"],
                data["base_cost"], data["tax_amount"], data["total_amount"],
                1 if data["is_paid"] else 0,
                data["jalali_date"], data["jalali_year"], data["jalali_month"], data["jalali_day"],
                data["gregorian_date"], data.get("docx_path", "")
            ))
            return cur.lastrowid

    def update_docx_path(self, rec_id: int, docx_path: str):
        with self.connect() as conn:
            conn.execute("UPDATE receptions SET docx_path = ? WHERE id = ?", (docx_path, rec_id))

    def toggle_paid(self, rec_id: int, is_paid: bool):
        with self.connect() as conn:
            conn.execute("UPDATE receptions SET is_paid = ? WHERE id = ?", (1 if is_paid else 0, rec_id))

    def delete_reception(self, rec_id: int):
        with self.connect() as conn:
            conn.execute("DELETE FROM receptions WHERE id = ?", (rec_id,))

    def get_all(self):
        with self.connect() as conn:
            return conn.execute("SELECT * FROM receptions ORDER BY id DESC").fetchall()


class LabReceptionAndroidApp(App):
    def build(self):
        Window.clearcolor = (0.04, 0.07, 0.14, 1)
        if platform == "android":
            try:
                from android.permissions import request_permissions, Permission
                request_permissions([Permission.WRITE_EXTERNAL_STORAGE, Permission.READ_EXTERNAL_STORAGE])
            except Exception:
                pass

        self.base_dir = get_storage_dir()
        self.template_path = self.base_dir / TEMPLATE_NAME
        self.output_dir = self.base_dir / OUTPUT_DIR_NAME
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.db = ReceptionDB(self.base_dir)
        self.jy, self.jm, self.jd, self.today_str = get_today_jalali()

        root = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10))

        top_bar = BoxLayout(orientation="horizontal", size_hint_y=None, height=dp(52), spacing=dp(8))
        title_lbl = Label(
            text=fa("پذیرش و مالی خورشید فارمد"),
            bold=True,
            font_size=dp(18),
            color=(1, 1, 1, 1)
        )
        date_lbl = Label(
            text=fa(f"{self.today_str} ({PERSIAN_MONTHS[self.jm]})"),
            font_size=dp(13),
            color=(0.49, 0.83, 0.99, 1)
        )
        top_bar.add_widget(title_lbl)
        top_bar.add_widget(date_lbl)
        root.add_widget(top_bar)

        stats_grid = GridLayout(cols=3, size_hint_y=None, height=dp(76), spacing=dp(8))
        self.yearly_lbl = Label(text=fa("سالانه:\n0"), halign="center", font_size=dp(12), color=(1, 1, 1, 1))
        self.monthly_lbl = Label(text=fa("ماهانه:\n0"), halign="center", font_size=dp(12), color=(1, 1, 1, 1))
        self.unpaid_lbl = Label(text=fa("بدهی:\n0"), halign="center", font_size=dp(12), color=(1, 0.7, 0.3, 1))
        stats_grid.add_widget(self.yearly_lbl)
        stats_grid.add_widget(self.monthly_lbl)
        stats_grid.add_widget(self.unpaid_lbl)
        root.add_widget(stats_grid)

        scroll = ScrollView(size_hint=(1, 0.56))
        form_box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(8), padding=(0, dp(4)))
        form_box.bind(minimum_height=form_box.setter("height"))

        self.name_in = TextInput(hint_text=fa("نام درخواست‌کننده *"), multiline=False, size_hint_y=None, height=dp(44))
        self.phone_in = TextInput(hint_text=fa("شماره تلفن *"), input_filter="int", multiline=False, size_hint_y=None, height=dp(44), font_size=dp(16))
        self.desc_in = TextInput(hint_text=fa("شرح درخواست"), multiline=True, size_hint_y=None, height=dp(64))
        self.cost_in = TextInput(hint_text=fa("هزینه پایه (ریال) *"), input_filter="float", multiline=False, size_hint_y=None, height=dp(48), font_size=dp(17))
        self.cost_in.bind(text=self.update_calc)

        tax_row = BoxLayout(orientation="horizontal", size_hint_y=None, height=dp(42), spacing=dp(8))
        self.tax_chk = CheckBox(active=False, size_hint_x=None, width=dp(36))
        self.tax_chk.bind(active=self.update_calc)
        tax_txt = Label(text=fa("مشمول مالیات (%)"), size_hint_x=None, width=dp(120), font_size=dp(13))
        self.tax_pct_in = TextInput(hint_text="9", input_filter="float", multiline=False, font_size=dp(15))
        self.tax_pct_in.bind(text=self.update_calc)
        tax_row.add_widget(self.tax_chk)
        tax_row.add_widget(tax_txt)
        tax_row.add_widget(self.tax_pct_in)

        self.total_preview = Label(text=fa("جمع کل: 0 ریال"), bold=True, font_size=dp(15), size_hint_y=None, height=dp(34))

        paid_row = BoxLayout(orientation="horizontal", size_hint_y=None, height=dp(40), spacing=dp(8))
        self.paid_chk = CheckBox(active=False, size_hint_x=None, width=dp(36))
        paid_lbl = Label(text=fa("پرداخت شده است"), font_size=dp(13))
        paid_row.add_widget(self.paid_chk)
        paid_row.add_widget(paid_lbl)

        save_btn = Button(
            text=fa("ثبت پذیرش و تولید فایل"),
            size_hint_y=None,
            height=dp(48),
            background_color=(0.09, 0.64, 0.29, 1),
            bold=True
        )
        save_btn.bind(on_press=self.submit_record)

        for w in [self.name_in, self.phone_in, self.desc_in, self.cost_in, tax_row, self.total_preview, paid_row, save_btn]:
            form_box.add_widget(w)

        scroll.add_widget(form_box)
        root.add_widget(scroll)

        self.list_box = BoxLayout(orientation="vertical", size_hint=(1, 0.34), spacing=dp(6))
        list_scroll = ScrollView()
        self.records_container = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(6))
        self.records_container.bind(minimum_height=self.records_container.setter("height"))
        list_scroll.add_widget(self.records_container)
        self.list_box.add_widget(list_scroll)
        root.add_widget(self.list_box)

        self.refresh_ui()
        return root

    def update_calc(self, *args):
        try:
            base = float(self.cost_in.text or 0)
        except ValueError:
            base = 0.0
        pct = 0.0
        if self.tax_chk.active:
            try:
                pct = float(self.tax_pct_in.text or 0)
            except ValueError:
                pct = 0.0
        total = base * (1.0 + pct / 100.0)
        self.total_preview.text = fa(f"جمع کل: {format_money(total)} ریال")

    def submit_record(self, instance):
        name = self.name_in.text.strip()
        phone = self.phone_in.text.strip()
        if not name or not phone:
            self.show_msg("خطا", "نام درخواست‌کننده و شماره تلفن الزامی است.")
            return

        try:
            base = float(self.cost_in.text or 0)
        except ValueError:
            base = 0.0
        pct = float(self.tax_pct_in.text or 0) if self.tax_chk.active else 0.0
        tax_amt = base * (pct / 100.0)
        total = base + tax_amt
        is_paid = self.paid_chk.active
        jy, jm, jd, j_str = get_today_jalali()

        rec = {
            "applicant_name": name,
            "phone": phone,
            "description": self.desc_in.text.strip(),
            "tax_exempt": not self.tax_chk.active,
            "tax_mode_label": "مشمول مالیات" if self.tax_chk.active else "معاف از مالیات",
            "tax_percent": pct,
            "base_cost": base,
            "tax_amount": tax_amt,
            "total_amount": total,
            "is_paid": is_paid,
            "payment_status": "پرداخت شده" if is_paid else "پرداخت نشده",
            "jalali_date": j_str,
            "jalali_year": jy,
            "jalali_month": jm,
            "jalali_day": jd,
            "gregorian_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        rec_id = self.db.insert_reception(rec)
        rec["id"] = rec_id
        out_path = self.output_dir / f"پذیرش_{rec_id:04d}_{safe_filename(name)}_{j_str.replace('/', '-')}.docx"
        saved_file = generate_reception_docx(self.template_path, out_path, rec)
        self.db.update_docx_path(rec_id, str(saved_file))

        self.name_in.text = ""
        self.phone_in.text = ""
        self.desc_in.text = ""
        self.cost_in.text = ""
        self.paid_chk.active = False

        self.refresh_ui()
        self.show_msg("ثبت شد", f"پذیرش RCP-{rec_id:04d} ثبت شد:\n{saved_file}")

    def refresh_ui(self):
        rows = self.db.get_all()
        jy, jm, _, _ = get_today_jalali()
        yearly_paid = sum(r["total_amount"] for r in rows if r["is_paid"] == 1 and r["jalali_year"] == jy)
        monthly_paid = sum(r["total_amount"] for r in rows if r["is_paid"] == 1 and r["jalali_year"] == jy and r["jalali_month"] == jm)
        unpaid_sum = sum(r["total_amount"] for r in rows if r["is_paid"] == 0)

        self.yearly_lbl.text = fa(f"سال {jy}:\n{format_money(yearly_paid)}")
        self.monthly_lbl.text = fa(f"{PERSIAN_MONTHS[jm]}:\n{format_money(monthly_paid)}")
        self.unpaid_lbl.text = fa(f"پرداخت‌نشده:\n{format_money(unpaid_sum)}")

        self.records_container.clear_widgets()
        for r in rows:
            item_row = BoxLayout(orientation="horizontal", size_hint_y=None, height=dp(44), spacing=dp(6))
            status_txt = "پرداخت شده" if r["is_paid"] else "پرداخت نشده"
            info_btn = Button(
                text=fa(f"RCP-{r['id']:04d} | {r['applicant_name']} | {format_money(r['total_amount'])} | {status_txt}"),
                font_size=dp(11.5),
                background_color=(0.12, 0.18, 0.29, 1)
            )
            info_btn.bind(on_press=lambda _, rec_id=r["id"], cur_paid=bool(r["is_paid"]): self.toggle_payment_status(rec_id, not cur_paid))

            del_btn = Button(
                text=fa("حذف"),
                size_hint_x=None,
                width=dp(56),
                font_size=dp(12),
                background_color=(0.86, 0.15, 0.15, 1)
            )
            del_btn.bind(on_press=lambda _, rec_id=r["id"], fpath=r["docx_path"]: self.delete_item(rec_id, fpath))

            item_row.add_widget(del_btn)
            item_row.add_widget(info_btn)
            self.records_container.add_widget(item_row)

    def toggle_payment_status(self, rec_id: int, new_paid: bool):
        self.db.toggle_paid(rec_id, new_paid)
        self.refresh_ui()

    def delete_item(self, rec_id: int, fpath: str):
        self.db.delete_reception(rec_id)
        if fpath:
            p = Path(fpath)
            if p.exists():
                try:
                    p.unlink()
                except OSError:
                    pass
        self.refresh_ui()

    def show_msg(self, title: str, msg: str):
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10))
        lbl = Label(text=fa(msg), font_size=dp(13))
        btn = Button(text=fa("باشه"), size_hint_y=None, height=dp(40))
        box.add_widget(lbl)
        box.add_widget(btn)
        pop = Popup(title=fa(title), content=box, size_hint=(0.85, 0.4))
        btn.bind(on_press=pop.dismiss)
        pop.open()


if __name__ == "__main__":
    LabReceptionAndroidApp().run()
