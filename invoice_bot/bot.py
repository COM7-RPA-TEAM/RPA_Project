import os
import sys
import time
import re
from playwright.sync_api import expect
from d365_automation.base_bot import BasePlaywrightBot
from d365_automation.excel_reader import ExcelReader

# ตั้งค่า encoding ของ stdout ให้เป็น UTF-8 (กัน sys.stdout=None ใน .exe windowed)
try:
    if sys.stdout is not None and sys.stdout.encoding != 'utf-8':
        sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass


# ฟอร์มที่พิมพ์ (เมนู View ใน D365) — ใช้ฟอร์มนี้เท่านั้น
VIEW_OPTION = "Invoice/Receipt V2 (GI)"


class D365InvoiceBot(BasePlaywrightBot):
    """
    คลาสบอท RPA สำหรับ "อ่าน Invoice ที่ระบุในไฟล์ Excel -> ค้นหา/Filter ใน D365 F&O
    -> เปิด View Invoice Form -> Export เป็น PDF ลงเครื่อง"

    ออกแบบให้ปรับเปลี่ยนได้จาก config (ไม่ต้องแก้โค้ดหลัก):
      - menu_item        : Menu item ของ List page ที่จะเปิด (ค่าเริ่มต้น = CustInvoiceJournal
                           = Sales invoice journal / posted customer invoices)
      - invoice_column   : ชื่อคอลัมน์ใน Excel ที่เก็บเลขที่ Invoice
      - filter_field     : ป้ายชื่อคอลัมน์ในตาราง D365 ที่จะใช้ Quick Filter (เช่น "Invoice")
      - download_dir     : โฟลเดอร์ปลายทางสำหรับเก็บไฟล์ PDF
      - print_button_label / preview_menu_label : ป้ายปุ่มบน Action Pane (ปรับตามภาษา/เวอร์ชัน)
    """

    def __init__(self, base_url, email, password, company="gi",
                 menu_item="CustInvoiceJournal",
                 invoice_column="InvoiceNumber",
                 filter_field="Invoice",
                 download_dir="Downloads/Invoices",
                 slow_mo=1000, headless=False, debug=False, auth_state_path=None,
                 channel=None, stop_event=None, on_progress=None, close_delay=10):
        super().__init__(base_url, email, password, slow_mo, headless,
                         auth_state_path=auth_state_path, channel=channel)
        self.company = company
        self.menu_item = menu_item
        self.invoice_column = invoice_column
        self.filter_field = filter_field
        self.view_option = VIEW_OPTION
        self.debug = debug
        # สำหรับการสั่งหยุดกลางคัน + รายงานความคืบหน้า (ใช้กับ UI)
        self.stop_event = stop_event
        self.on_progress = on_progress
        self.close_delay = close_delay
        # แปลงเป็น absolute path เพื่อให้ Playwright save_as ทำงานได้ชัวร์
        self.download_dir = os.path.abspath(download_dir)
        os.makedirs(self.download_dir, exist_ok=True)
        self.debug_dir = os.path.join(self.download_dir, "_debug")
        if self.debug:
            os.makedirs(self.debug_dir, exist_ok=True)
        # ใช้ร่วมกับ download listener
        self._current_invoice = None
        self._last_download_path = None

    def _attach_download_listener(self):
        """ติดตั้งตัวดัก event 'download' บน context เพื่อบันทึกไฟล์อัตโนมัติทุกครั้งที่มี download"""
        def _on_download(download):
            try:
                inv = self._current_invoice or "unknown"
                path = self._save_download(download, inv)
                self._last_download_path = path
                print(f"📥 รับไฟล์ download อัตโนมัติ: {path}")
            except Exception as e:
                print(f"⚠️ บันทึกไฟล์ download ไม่สำเร็จ: {e}")
        try:
            self.context.on("download", _on_download)
        except Exception as e:
            print(f"⚠️ ติดตั้ง download listener ไม่สำเร็จ: {e}")

    def _debug_shot(self, name):
        """บันทึก screenshot สำหรับ diagnostic (ทำงานเฉพาะเมื่อ debug=True)"""
        if not self.debug:
            return
        try:
            self._refresh_active_page()
            safe = re.sub(r"[^A-Za-z0-9_.-]", "_", name)
            path = os.path.join(self.debug_dir, f"{safe}.png")
            self.page.screenshot(path=path, full_page=True)
            print(f"📸 [debug] บันทึก screenshot: {path}")
        except Exception as e:
            print(f"⚠️ [debug] บันทึก screenshot ไม่ได้: {e}")

    def _debug_html(self, name):
        """บันทึก HTML ของหน้าปัจจุบัน (ทำงานเฉพาะเมื่อ debug=True)"""
        if not self.debug:
            return
        try:
            safe = re.sub(r"[^A-Za-z0-9_.-]", "_", name)
            path = os.path.join(self.debug_dir, f"{safe}.html")
            with open(path, "w", encoding="utf-8") as f:
                f.write(self.page.content())
            print(f"📝 [debug] บันทึก HTML: {path}")
        except Exception as e:
            print(f"⚠️ [debug] บันทึก HTML ไม่ได้: {e}")

    def _dlog(self, msg):
        """log ขั้นตอนย่อยพร้อมเวลา (เฉพาะ debug) — ใช้ดูว่าค้างที่ขั้นไหน"""
        if self.debug:
            print(f"🐞 {time.strftime('%H:%M:%S')} {msg}")

    # ------------------------------------------------------------------ #
    #  Helper: เปิดหน้า List page ของ Invoice ด้วย Deep link               #
    # ------------------------------------------------------------------ #
    def open_invoice_list(self):
        """เปิดหน้า List page ของ Invoice ด้วย URL ลิงก์ตรง (Deep link) เพื่อความเสถียร"""
        self._refresh_active_page()
        list_url = f"{self.base_url.split('?')[0]}?cmp={self.company}&mi={self.menu_item}"
        print(f"🌐 กำลังเปิดหน้ารายการ Invoice: {list_url}")
        self.page.goto(list_url, timeout=60000)
        self.page.wait_for_load_state("networkidle")
        self.page.wait_for_timeout(3000)
        self._refresh_active_page()
        self._debug_shot("01_invoice_list_page")
        if self.debug:
            try:
                html_path = os.path.join(self.debug_dir, "01_invoice_list_page.html")
                with open(html_path, "w", encoding="utf-8") as f:
                    f.write(self.page.content())
                print(f"📝 [debug] บันทึก HTML: {html_path}")
            except Exception as e:
                print(f"⚠️ [debug] บันทึก HTML ไม่ได้: {e}")

    # ------------------------------------------------------------------ #
    #  Helper: Quick Filter หา Invoice ตามเลขที่                           #
    # ------------------------------------------------------------------ #
    def filter_invoice(self, invoice_number):
        """
        ใช้ช่อง Quick Filter ด้านบนตารางเพื่อกรองเฉพาะ Invoice ที่ต้องการ
        คืนค่า True ถ้ากรองแล้วพบอย่างน้อย 1 แถว
        """
        print(f"🔎 กำลัง Filter หา Invoice: {invoice_number}")
        try:
            # 1. หา input ของ Quick Filter (มักมี aria-label ว่า 'Filter')
            qf = None
            qf_selectors = [
                "input[name='QuickFilter_Input']",
                "input[id$='QuickFilter_Input_input']",
                "input[aria-label='Filter']",
                "input[placeholder*='Filter']",
                "input[aria-label*='Filter']",
            ]
            for sel in qf_selectors:
                try:
                    loc = self.page.locator(sel).first
                    if loc.is_visible(timeout=2000):
                        qf = loc
                        break
                except Exception:
                    continue
            if qf is None:
                print("⚠️ ไม่พบช่อง Quick Filter — ลองค้นจากกริดโดยตรง")
                return self._row_exists(invoice_number)

            # 2. พิมพ์เลขที่ Invoice แล้ว "เลือกฟิลด์ Invoice" ใน dropdown ให้ชัดเจน
            #    D365 จำฟิลด์ที่เลือกครั้งก่อน (เช่น Currency) ถ้ากด Enter เฉยๆ
            #    จะกรองด้วยฟิลด์นั้นแล้วหาไม่เจอ จึงต้องคลิก option ที่ชื่อตรงตัว
            #    (เทียบชื่อก่อน ':' แบบ exact เพื่อไม่ให้ชนกับ "Invoice account"/"Invoice amount")
            safe_inv = re.sub(r'[^A-Za-z0-9_.-]', '_', str(invoice_number))
            for attempt in (1, 2):
                self._dlog(f"[filter {attempt}] คลิกช่อง Quick Filter")
                qf.click(timeout=10000)
                qf.fill("", timeout=10000)
                self._dlog(f"[filter {attempt}] พิมพ์เลขที่ {invoice_number}")
                qf.press_sequentially(str(invoice_number), delay=50, timeout=15000)
                self.page.wait_for_timeout(800)
                self._debug_shot(f"01a_typed_{safe_inv}_{attempt}")
                self._debug_html(f"01a_typed_{safe_inv}_{attempt}")
                self._dlog(f"[filter {attempt}] เลือกฟิลด์ '{self.filter_field}' ใน dropdown")
                if not self._select_quick_filter_field(self.filter_field):
                    print(f"⚠️ เลือกฟิลด์ '{self.filter_field}' ใน Quick Filter ไม่ได้ — กด Enter แทน")
                    qf.press("Enter", timeout=10000)
                self._dlog(f"[filter {attempt}] รอหน้าโหลด (networkidle)")
                try:
                    self.page.wait_for_load_state("networkidle", timeout=20000)
                except Exception:
                    print("⚠️ รอ networkidle เกิน 20 วินาที — ทำต่อ")
                self.page.wait_for_timeout(3000)
                self._debug_shot(f"01b_filtered_{safe_inv}_{attempt}")
                self._dlog(f"[filter {attempt}] ตรวจหาแถวในกริด")

                found = self._row_exists(invoice_number)
                if found:
                    print(f"✅ พบ Invoice {invoice_number} ในตารางแล้ว")
                    return True
                if attempt == 1:
                    print(f"🔁 ยังไม่พบ Invoice {invoice_number} — ลอง Filter ใหม่อีกครั้ง")

            print(f"⚠️ ไม่พบ Invoice {invoice_number} หลัง Filter")
            return False

        except Exception as e:
            print(f"❌ เกิดข้อผิดพลาดขณะ Filter Invoice {invoice_number}: {e}")
            return False

    def _select_quick_filter_field(self, field_label):
        """
        คลิก option ใน dropdown ของ Quick Filter ที่ชื่อฟิลด์ตรงกับ field_label แบบ exact
        โครงสร้างจริงของ D365:
          <li role="option" class="quickFilter-listItem">
            <span class="quickFilter-listFieldName">Invoice</span> "<span ...>SI25003160</span>"
          </li>
        เครื่องหมาย ':' ที่เห็นบนจอไม่ได้อยู่ในข้อความของ element จึงห้ามใช้ ':' แยกชื่อฟิลด์
        คืนค่า True ถ้าคลิกได้
        """
        target = " ".join(field_label.split()).lower()
        # :visible กันหยิบ dropdown ของฟอร์มอื่นที่ซ่อนอยู่ในหน้าเดียวกัน
        options = self.page.locator(
            "li.quickFilter-listItem:visible, [id$='QuickFilter_listbox'] [role='option']:visible"
        )
        try:
            options.first.wait_for(state="visible", timeout=5000)
        except Exception:
            self._dlog("dropdown ของ Quick Filter ไม่เปิดภายใน 5 วินาที")
            return False

        seen = []
        try:
            for i in range(options.count()):
                opt = options.nth(i)
                name_el = opt.locator(".quickFilter-listFieldName")
                if name_el.count():
                    name = name_el.first.inner_text(timeout=2000)
                else:
                    # เผื่อ D365 เปลี่ยน class: ตัดส่วน  : "ค่า"  หรือ  "ค่า"  ท้ายข้อความออก
                    name = re.sub(r'\s*:?\s*".*$', "", opt.inner_text(timeout=2000), flags=re.S)
                name = " ".join(name.split())
                seen.append(name)
                if name.lower() == target:
                    opt.click(timeout=10000)
                    print(f"✔️ Quick Filter ใช้ฟิลด์: {name}")
                    return True
            print(f"⚠️ ไม่มีฟิลด์ '{field_label}' ใน dropdown — ที่เห็น: {seen}")
        except Exception as e:
            print(f"⚠️ เลือกฟิลด์ Quick Filter ผิดพลาด: {e}")
        return False

    def _row_exists(self, invoice_number):
        """
        ตรวจว่ามีแถวที่แสดงเลขที่ Invoice ตรงกันในกริดหรือไม่ และเลือก (คลิก) แถวนั้น
        D365 render cell ของกริดเป็น <input>/link โดยมี control name = CustInvoiceJour_InvoiceNum
        จึงจับด้วย name โดยตรง (get_by_text จะหาไม่เจอเพราะค่าอยู่ใน input value)
        """
        target = str(invoice_number).strip()

        # วิธีที่ 1: จับ cell ของคอลัมน์ Invoice ในกริดแล้วเทียบค่า
        #   D365 render cell เป็น <input> id = CustInvoiceJour_InvoiceNum_Grid_<...>_input
        #   พร้อม attribute value/title = เลขที่ Invoice (ต้องใช้ชื่อที่มี _Grid)
        try:
            cells = self.page.locator(
                "input[id*='CustInvoiceJour_InvoiceNum_Grid'][id$='_input']"
            )
            count = cells.count()
            for i in range(min(count, 30)):
                c = cells.nth(i)
                val = ""
                try:
                    val = (c.get_attribute("value")
                           or c.get_attribute("title") or "").strip()
                except Exception:
                    val = ""
                if val == target:
                    c.click()  # เลือกแถว (row จะถูก highlight)
                    self.page.wait_for_timeout(800)
                    return True
        except Exception:
            pass

        # วิธีที่ 2 (fallback): จับด้วยข้อความ (เผื่อ cell เป็น link/span)
        try:
            cell = self.page.get_by_text(target, exact=True).first
            expect(cell).to_be_visible(timeout=5000)
            cell.click()
            self.page.wait_for_timeout(800)
            return True
        except Exception:
            return False

    # ------------------------------------------------------------------ #
    #  Helper: เปิด View invoice form แล้ว Export PDF                      #
    # ------------------------------------------------------------------ #
    def download_invoice_pdf(self, invoice_number):
        """
        เปิดเอกสาร Invoice (Preview/Print) แล้ว Export เป็นไฟล์ PDF ลงเครื่อง
        ใช้ flow มาตรฐานของ SSRS Report Viewer ใน D365 F&O
        """
        print(f"🖨️  เริ่มขั้นตอน View & Export PDF ของ Invoice: {invoice_number}")
        try:
            safe = re.sub(r"[^A-Za-z0-9_.-]", "_", str(invoice_number))

            # 1. ให้แน่ใจว่าอยู่บนแท็บ Action Pane "Invoice" (กลุ่ม Document → ปุ่ม View)
            self._click_first_visible([
                # ต้องตรงชื่อ "Invoice" ทั้งคำ — ห้ามใช้ has-text เพราะจะไปโดนเมนูฟอร์มอื่น
                # เช่น "Invoice/Receipt" หรือ "Generate intercompany invoice"
                "button[id$='_Invoice_button']",
                "[role='tab']:has(:text-is('Invoice'))",
                "button:has(:text-is('Invoice'))",
            ], required=False)
            self.page.wait_for_timeout(800)
            self._debug_shot(f"02_{safe}_before_view")

            # 2. กดปุ่ม "View" (MenuButton flyout) ในกลุ่ม Document
            clicked = self._click_first_visible([
                "button[name='View']",
                "[data-dyn-controlname='View']",
            ])
            if not clicked:
                print("❌ หาปุ่ม View บน Action Pane ไม่เจอ")
                return False
            self.page.wait_for_timeout(1500)
            self._debug_shot(f"03_{safe}_view_flyout")

            # 3. เลือกเอกสารที่จะดูจาก flyout — ต้อง match แบบ exact
            #    เพราะมีทั้ง "Invoice/Receipt", "Invoice/Receipt (GI)" และ "Invoice/Receipt V2 (GI)"
            #    (V2 อยู่ท้ายรายการ ต้องเลื่อน dropdown ลงไปหา)
            #    เตรียมดักทั้งกรณีเปิด tab ใหม่ (PDF) และกรณี trigger download ไว้ก่อนคลิก
            menu = self._scroll_flyout_to(self.view_option)
            if menu is None:
                print(f"❌ หาเมนู '{self.view_option}' ใน flyout ไม่เจอ")
                self._debug_shot(f"03b_{safe}_flyout_miss")
                return False

            # ยืนยันชื่อเมนูจริงบนหน้าจอก่อนคลิก — ถ้าไม่ใช่ฟอร์มที่กำหนดให้หยุด ไม่พิมพ์ฟอร์มอื่นแทน
            actual = " ".join(menu.inner_text(timeout=5000).split())
            if actual != self.view_option:
                print(f"❌ เมนูที่พบคือ '{actual}' ไม่ใช่ '{self.view_option}' — ไม่พิมพ์ใบนี้")
                return False
            self._debug_shot(f"03c_{safe}_form_selected")

            # ดัก download อัตโนมัติผ่าน event listener (ตั้งไว้ก่อนคลิก)
            self._current_invoice = invoice_number
            self._last_download_path = None

            menu.click()
            print(f"🧾 เลือกเมนู: {actual} — กำลัง generate report...")
            self._wait_processing_done()
            self._handle_print_dialog()      # เผื่อมี Print destination dialog
            self._wait_processing_done()
            self.page.wait_for_timeout(2500)
            self._debug_shot(f"04_{safe}_after_view")

            # 4. หาไฟล์ตามลำดับ: download อัตโนมัติ → แท็บใหม่(PDF) → ปุ่ม Export ใน viewer
            saved_path = self._last_download_path
            if not saved_path:
                saved_path = self._grab_pdf_from_new_tab(invoice_number)
            if not saved_path:
                saved_path = self._export_report_to_pdf(invoice_number)
            if not saved_path and self._last_download_path:
                saved_path = self._last_download_path
            if not saved_path:
                self._debug_shot(f"05_{safe}_report_viewer")
            if saved_path:
                print(f"✅ ดาวน์โหลด PDF สำเร็จ: {saved_path}\n")
                print("-" * 40)
                return True
            return False

        except Exception as e:
            print(f"❌ เกิดข้อผิดพลาดขณะ Export PDF ของ Invoice {invoice_number}: {e}")
            return False

    def _scroll_flyout_to(self, label, max_scrolls=20):
        """
        เลื่อน dropdown ของปุ่ม View ลงด้วยล้อเมาส์จนเห็นเมนูชื่อ label (ตรงทั้งคำ)
        รองรับกรณีที่ D365 โหลดรายการท้ายๆ เมื่อเลื่อนลงเท่านั้น
        คืน locator ของเมนู หรือ None ถ้าเลื่อนจนสุดแล้วไม่พบ
        """
        target = self.page.get_by_text(label, exact=True).locator("visible=true")
        # วางเมาส์บนรายการแรกๆ ของ dropdown เพื่อให้ล้อเมาส์เลื่อนเฉพาะ dropdown
        anchor = self.page.get_by_text(
            re.compile(r"^\s*Invoice/(Receipt|Tax)\b.*$")).locator("visible=true").first
        try:
            anchor.wait_for(state="visible", timeout=8000)
            anchor.hover(timeout=5000)
        except Exception:
            print("⚠️ ไม่เห็นรายการใน dropdown ของปุ่ม View")
        for i in range(max_scrolls + 1):
            if target.count():
                menu = target.first
                menu.scroll_into_view_if_needed(timeout=5000)
                print(f"🖱️ พบเมนู '{label}' ใน dropdown (เลื่อนลง {i} ครั้ง)")
                return menu
            if i < max_scrolls:
                self.page.mouse.wheel(0, 150)
                self.page.wait_for_timeout(300)
        return None

    def _wait_processing_done(self, timeout=90000):
        """รอ dialog 'Processing operation - Show invoice' ปรากฏแล้วหายไป (report gen เสร็จ)"""
        try:
            dlg = self.page.locator("div[role='dialog']").filter(
                has_text=re.compile("Processing operation|Show invoice|กำลังประมวลผล", re.I)
            ).first
            if dlg.is_visible(timeout=4000):
                print("⏳ รอระบบ generate report (Processing operation)...")
                expect(dlg).to_be_hidden(timeout=timeout)
                print("✅ generate report เสร็จแล้ว")
                self.page.wait_for_timeout(1500)
        except Exception:
            # ไม่มี dialog ก็ไม่เป็นไร
            pass

    def _save_download(self, download, invoice_number):
        """บันทึกอ็อบเจกต์ download ของ Playwright ลง download_dir"""
        safe = re.sub(r"[^A-Za-z0-9_.-]", "_", str(invoice_number))
        target = os.path.join(self.download_dir, f"{safe}.pdf")
        download.save_as(target)
        return target

    def _grab_pdf_from_new_tab(self, invoice_number):
        """
        บาง report เปิด PDF ในแท็บใหม่ — ตรวจหา page ที่เพิ่งเปิดและมี URL เป็น PDF/blob
        แล้วดึงเนื้อหามาบันทึกเป็นไฟล์
        """
        try:
            pages = list(self.context.pages)
            for pg in pages:
                if pg == self.page:
                    continue
                try:
                    url = pg.url or ""
                except Exception:
                    continue
                if url and (".pdf" in url.lower() or url.startswith("blob:")
                            or "report" in url.lower()):
                    safe = re.sub(r"[^A-Za-z0-9_.-]", "_", str(invoice_number))
                    target = os.path.join(self.download_dir, f"{safe}.pdf")
                    # ดึงไฟล์ผ่าน request ของ context (แนบ cookie/session อัตโนมัติ)
                    try:
                        resp = self.context.request.get(url)
                        with open(target, "wb") as f:
                            f.write(resp.body())
                        print(f"📥 ดึง PDF จากแท็บใหม่สำเร็จ: {url[:80]}")
                        return target
                    except Exception as e:
                        print(f"⚠️ ดึง PDF จากแท็บใหม่ไม่สำเร็จ: {e}")
        except Exception:
            pass
        return None

    def _handle_print_dialog(self):
        """ตั้งค่า Print destination ใน dialog ให้เป็น Screen/PDF แล้วกด OK (ถ้ามี dialog)"""
        try:
            dialog = self.page.locator("div[role='dialog']").filter(
                has_text=re.compile("Print destination|Destination|พิมพ์", re.I)
            ).first
            if dialog.is_visible(timeout=4000):
                print("📋 พบ Print destination dialog — กำลังตั้งค่าและยืนยัน")
                # กด OK เพื่อใช้ค่าปริยาย (โดยทั่วไป Screen จะ render report ออกมาเลย)
                ok = dialog.locator(
                    "button[name='OkButton'], button:has-text('OK')"
                ).first
                expect(ok).to_be_enabled(timeout=10000)
                ok.click()
                self.page.wait_for_timeout(2500)
        except Exception:
            # ไม่มี dialog ก็ไม่เป็นไร — บาง flow เปิด report viewer ตรงๆ
            pass

    def _export_report_to_pdf(self, invoice_number):
        """
        ใน D365 SSRS HTML Report Viewer: กดปุ่ม "Export" (toolbar) -> เลือก "PDF"
        ไฟล์ที่ดาวน์โหลดจะถูกดักโดย download listener (self._last_download_path)
        คืนค่า path ของไฟล์ที่บันทึก หรือ None ถ้าล้มเหลว
        """
        self._last_download_path = None

        # 0. รอให้ Report Viewer โหลดเสร็จ โดย poll หาปุ่ม "Export" สูงสุด ~40 วินาที
        #    (report บางใบ generate ช้า — กันการหา selector ก่อน viewer พร้อม)
        export_btn, scope = None, None
        export_selectors = [
            "button:has-text('Export')",
            "a:has-text('Export')",
            "[role='menuitem']:has-text('Export')",
            "[role='button']:has-text('Export')",
            "[title='Export']",
            "span:has-text('Export')",
        ]
        deadline_loops = 40  # ~40 * 1s
        for _ in range(deadline_loops):
            for sc in [self.page] + list(self.page.frames):
                for sel in export_selectors:
                    loc = sc.locator(sel).first
                    try:
                        if loc.is_visible(timeout=300):
                            export_btn, scope = loc, sc
                            break
                    except Exception:
                        continue
                if export_btn:
                    break
            if export_btn:
                break
            self.page.wait_for_timeout(700)

        if export_btn is None:
            print("⚠️ ไม่สามารถจับปุ่ม Export PDF ใน Report Viewer ได้ (รอจนหมดเวลา)")
            self._dump_frames_html(invoice_number)
            return None

        try:
            print("🎯 พบปุ่ม Export ใน Report Viewer — กำลังกดและเลือก PDF")
            export_btn.click()
            self.page.wait_for_timeout(1000)

            # 2. เลือก PDF จากเมนูที่เด้งออกมา (อาจอยู่คนละ scope)
            clicked_pdf = False
            for sc in [scope, self.page] + list(self.page.frames):
                if self._click_first_visible([
                    "a:has-text('PDF')",
                    "button:has-text('PDF')",
                    "[role='menuitem']:has-text('PDF')",
                    "[title*='PDF']",
                    "li:has-text('PDF')",
                ], scope=sc, required=False):
                    clicked_pdf = True
                    break

            if not clicked_pdf:
                print("⚠️ กด Export แล้วแต่หาเมนู PDF ไม่เจอ")

            # 3. รอ download listener รับไฟล์ (สูงสุด ~20 วินาที)
            for _ in range(40):
                if self._last_download_path:
                    return self._last_download_path
                self.page.wait_for_timeout(500)

        except Exception as e:
            print(f"⚠️ เกิดข้อผิดพลาดขณะกด Export: {e}")

        print("⚠️ กด Export/PDF แล้วแต่ไม่ได้รับไฟล์ภายในเวลาที่กำหนด")
        self._dump_frames_html(invoice_number)
        return None

    def _dump_frames_html(self, invoice_number):
        """[debug] บันทึก HTML ของ page หลัก + ทุก iframe เพื่อหา selector ของ viewer"""
        if not self.debug:
            return
        safe = re.sub(r"[^A-Za-z0-9_.-]", "_", str(invoice_number))
        scopes = [("main", self.page)] + [
            (f"frame{i}", fr) for i, fr in enumerate(self.page.frames)
        ]
        for tag, sc in scopes:
            try:
                html = sc.content()
                if "Export" in html or "report" in html.lower() or tag == "main":
                    path = os.path.join(self.debug_dir, f"viewer_{safe}_{tag}.html")
                    with open(path, "w", encoding="utf-8") as f:
                        f.write(html)
                    print(f"📝 [debug] dump viewer HTML: {path}")
            except Exception:
                continue

    # ------------------------------------------------------------------ #
    #  Utility                                                            #
    # ------------------------------------------------------------------ #
    def _click_first_visible(self, selectors, scope=None, required=True):
        """คลิก element ตัวแรกที่มองเห็นได้จาก list ของ selector — คืน True ถ้าคลิกสำเร็จ"""
        scope = scope or self.page
        for sel in selectors:
            try:
                loc = scope.locator(sel).first
                if loc.is_visible(timeout=2000):
                    loc.click()
                    return True
            except Exception:
                continue
        if required:
            print(f"⚠️ ไม่พบ element ที่คลิกได้จาก: {selectors}")
        return False

    # ------------------------------------------------------------------ #
    #  Main flow                                                          #
    # ------------------------------------------------------------------ #
    def read_invoices_from_excel(self, excel_file):
        """อ่านรายการเลขที่ Invoice จากไฟล์ Excel (คอลัมน์ตาม invoice_column)"""
        records = ExcelReader.read_data(
            excel_file, required_columns=[self.invoice_column]
        )
        return [
            str(r[self.invoice_column]).strip()
            for r in records
            if r.get(self.invoice_column) not in (None, "", "nan")
        ]

    def _stopped(self):
        """ถูกสั่งหยุดกลางคันหรือไม่ (ใช้กับปุ่ม Stop ใน UI)"""
        return self.stop_event is not None and self.stop_event.is_set()

    def run_flow(self, excel_file=None, invoice_list=None):
        """
        ทำงานครบวงจร: รับรายการ Invoice (จาก Excel หรือ list ที่ส่งมาตรงๆ)
        -> login -> วนแต่ละ Invoice: Filter -> View -> Export PDF

        ส่งได้อย่างใดอย่างหนึ่ง:
          - excel_file  : path ไฟล์ Excel (จะอ่านคอลัมน์ invoice_column)
          - invoice_list: list ของเลขที่ Invoice โดยตรง (เช่น พิมพ์จาก UI)
        """
        print("=== เริ่มการรันระบบ Invoice → PDF Bot ===")

        # 1. เตรียมรายการ Invoice
        if invoice_list is None:
            if not excel_file:
                print("⚠️ ไม่ได้ระบุแหล่งข้อมูล Invoice (excel_file หรือ invoice_list)")
                return
            invoice_list = self.read_invoices_from_excel(excel_file)

        # คลีน + ตัดค่าซ้ำ/ว่าง โดยรักษาลำดับ
        seen, cleaned = set(), []
        for inv in invoice_list:
            v = str(inv).strip()
            if v and v.lower() != "nan" and v not in seen:
                seen.add(v)
                cleaned.append(v)
        invoice_list = cleaned

        if not invoice_list:
            print("⚠️ ไม่มีเลขที่ Invoice ให้ประมวลผล หยุดการทำงาน")
            return
        total = len(invoice_list)
        print(f"📑 พบ Invoice ที่ต้องดาวน์โหลดทั้งหมด {total} รายการ\n")

        # 2. Login
        if not self.login_microsoft():
            print("❌ ไม่สามารถล็อกอินระบบได้ สิ้นสุดการทำงาน")
            self.close()
            return

        # ติดตั้งตัวดัก download อัตโนมัติ (หลังมี context พร้อมใช้งาน)
        self._attach_download_listener()

        # 3. เปิดหน้ารายการ Invoice ครั้งเดียว แล้ววนทำทีละใบ
        self.open_invoice_list()

        success, fail = [], []
        for idx, inv in enumerate(invoice_list, start=1):
            if self._stopped():
                print("🛑 ได้รับคำสั่งหยุด — ยกเลิกรายการที่เหลือ")
                break
            print(f"\n🌟 ({idx}/{total}) กำลังประมวลผล Invoice: {inv}")
            ok = False
            try:
                if self.filter_invoice(inv):
                    ok = self.download_invoice_pdf(inv)
            except Exception as e:
                print(f"❌ เกิดข้อผิดพลาดกับ Invoice {inv}: {e}")
            finally:
                (success if ok else fail).append(inv)
                # รายงานความคืบหน้าไปยัง UI (ถ้ามี)
                if self.on_progress:
                    try:
                        self.on_progress(idx, total, inv, ok)
                    except Exception:
                        pass
                # กลับไปหน้ารายการเพื่อเคลียร์ filter ก่อนทำใบถัดไป
                self.open_invoice_list()

        # 4. สรุปผล
        print("\n" + "=" * 50)
        print(f"🎉 เสร็จสิ้น! สำเร็จ {len(success)} / ทั้งหมด {total} ใบ")
        if fail:
            print(f"⚠️ ดาวน์โหลดไม่สำเร็จ {len(fail)} ใบ: {fail}")
        print(f"📁 ไฟล์ PDF ถูกบันทึกไว้ที่: {self.download_dir}")
        if self.close_delay:
            print(f"🔌 บอทจะปิดเบราว์เซอร์ภายใน {self.close_delay} วินาที...")
            time.sleep(self.close_delay)
        self.close()
        return {"success": success, "fail": fail, "download_dir": self.download_dir}
