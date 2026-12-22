"""
D365 F&O — Invoice → PDF  (Desktop UI)
========================================
หน้าจอ Tkinter สำหรับสั่งบอทดาวน์โหลด Invoice เป็น PDF
- รับ URL ของ D365 ได้ (flexible)
- เลือกแหล่ง Invoice ได้ 2 แบบ: นำเข้าไฟล์ Excel หรือพิมพ์เลขที่เอง (บรรทัดละ 1 เลข)
- เลือกโฟลเดอร์ปลายทางสำหรับเก็บไฟล์ PDF
- รัน/หยุด ได้ พร้อมแสดง log สดและความคืบหน้า

รันจาก source:  python ui.py   (หรือดับเบิลคลิก run_ui.bat)
build เป็น exe:  pyinstaller build.spec   (ได้ dist/InvoiceBot.exe)
"""
import os
import sys
import json
import queue
import threading
import traceback
import tkinter as tk
from tkinter import ttk, scrolledtext, filedialog, messagebox

# bootstrap path: ให้ import โมดูล bot (โฟลเดอร์เดียวกัน) และไลบรารีกลาง d365_automation (repo root) ได้
_HERE = os.path.dirname(os.path.abspath(__file__))
_ROOT = os.path.dirname(_HERE)
for _p in (_HERE, _ROOT):
    if _p not in sys.path:
        sys.path.insert(0, _p)

try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(_ROOT, ".env"))
except Exception:
    pass

from bot import D365InvoiceBot
from version import __version__
from d365_automation.excel_reader import ExcelReader


def app_dir():
    """โฟลเดอร์ฐานสำหรับเก็บ settings/auth_state — ข้าง .exe เมื่อ build แล้ว"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


SETTINGS_FILE = os.path.join(app_dir(), "invoice_ui_settings.json")
AUTH_STATE_FILE = os.path.join(app_dir(), "auth_state.json")

CHANNELS = {
    "Microsoft Edge (แนะนำ)": "msedge",
    "Google Chrome": "chrome",
    "Chromium (Playwright)": "",
}


class _QueueWriter:
    """ดักข้อความ print() ของบอทแล้วส่งเข้า queue เพื่อโชว์บน log ของ UI"""
    def __init__(self, q):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(("log", s))

    def flush(self):
        pass


class InvoiceBotUI:
    def __init__(self, root):
        self.root = root
        root.title(f"D365 Invoice → PDF Bot  v{__version__}")
        root.geometry("900x760")
        root.minsize(780, 640)

        self.queue = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None

        self._build_ui()
        self._load_settings()
        self.root.after(80, self._drain_queue)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ UI --
    def _build_ui(self):
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")

        pad = dict(padx=10, pady=4)
        frm = ttk.Frame(self.root, padding=12)
        frm.pack(fill="x")
        frm.columnconfigure(1, weight=1)
        r = 0

        # --- D365 URL ---
        ttk.Label(frm, text="D365 URL:").grid(row=r, column=0, sticky="w", **pad)
        self.url_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.url_var).grid(row=r, column=1, columnspan=2, sticky="ew", **pad)
        r += 1

        # --- Email / Password ---
        ttk.Label(frm, text="Email:").grid(row=r, column=0, sticky="w", **pad)
        self.email_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.email_var).grid(row=r, column=1, columnspan=2, sticky="ew", **pad)
        r += 1
        ttk.Label(frm, text="Password:").grid(row=r, column=0, sticky="w", **pad)
        self.pwd_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.pwd_var, show="•").grid(row=r, column=1, columnspan=2, sticky="ew", **pad)
        r += 1

        # --- Company ---
        ttk.Label(frm, text="Company (cmp):").grid(row=r, column=0, sticky="w", **pad)
        self.company_var = tk.StringVar(value="gi")
        ttk.Entry(frm, textvariable=self.company_var, width=18).grid(row=r, column=1, sticky="w", **pad)
        r += 1

        # --- Invoice source selector ---
        ttk.Separator(frm, orient="horizontal").grid(row=r, column=0, columnspan=3, sticky="ew", pady=6)
        r += 1
        ttk.Label(frm, text="แหล่งเลขที่ Invoice:").grid(row=r, column=0, sticky="w", **pad)
        self.src_var = tk.StringVar(value="excel")
        src_box = ttk.Frame(frm)
        src_box.grid(row=r, column=1, columnspan=2, sticky="w", **pad)
        ttk.Radiobutton(src_box, text="นำเข้าไฟล์ Excel", variable=self.src_var,
                        value="excel", command=self._toggle_src).pack(side="left")
        ttk.Radiobutton(src_box, text="พิมพ์เลขที่เอง", variable=self.src_var,
                        value="manual", command=self._toggle_src).pack(side="left", padx=12)
        r += 1

        # Excel file row
        ttk.Label(frm, text="ไฟล์ Excel:").grid(row=r, column=0, sticky="w", **pad)
        self.excel_var = tk.StringVar()
        self.excel_entry = ttk.Entry(frm, textvariable=self.excel_var)
        self.excel_entry.grid(row=r, column=1, sticky="ew", **pad)
        self.excel_btn = ttk.Button(frm, text="เลือกไฟล์…", command=self._browse_excel)
        self.excel_btn.grid(row=r, column=2, sticky="w", **pad)
        r += 1
        ttk.Label(frm, text="คอลัมน์:").grid(row=r, column=0, sticky="w", **pad)
        self.col_var = tk.StringVar(value="InvoiceNumber")
        ttk.Entry(frm, textvariable=self.col_var, width=24).grid(row=r, column=1, sticky="w", **pad)
        r += 1

        # Manual text box
        ttk.Label(frm, text="เลขที่ Invoice\n(บรรทัดละ 1 เลข):").grid(row=r, column=0, sticky="nw", **pad)
        self.manual_text = tk.Text(frm, height=5, font=("Consolas", 10))
        self.manual_text.grid(row=r, column=1, columnspan=2, sticky="ew", **pad)
        r += 1

        # --- Download folder ---
        ttk.Separator(frm, orient="horizontal").grid(row=r, column=0, columnspan=3, sticky="ew", pady=6)
        r += 1
        ttk.Label(frm, text="โฟลเดอร์ปลายทาง:").grid(row=r, column=0, sticky="w", **pad)
        self.dl_var = tk.StringVar(value=os.path.join(app_dir(), "Downloads", "Invoices"))
        ttk.Entry(frm, textvariable=self.dl_var).grid(row=r, column=1, sticky="ew", **pad)
        ttk.Button(frm, text="เลือกโฟลเดอร์…", command=self._browse_folder).grid(row=r, column=2, sticky="w", **pad)
        r += 1

        # --- Advanced options ---
        adv = ttk.LabelFrame(frm, text="ตัวเลือกขั้นสูง", padding=8)
        adv.grid(row=r, column=0, columnspan=3, sticky="ew", **pad)
        adv.columnconfigure(1, weight=1)
        adv.columnconfigure(3, weight=1)

        ttk.Label(adv, text="Menu item:").grid(row=0, column=0, sticky="w", padx=6, pady=3)
        self.menu_var = tk.StringVar(value="CustInvoiceJournal")
        ttk.Entry(adv, textvariable=self.menu_var).grid(row=0, column=1, sticky="ew", padx=6, pady=3)

        ttk.Label(adv, text="View option:").grid(row=0, column=2, sticky="w", padx=6, pady=3)
        self.view_var = tk.StringVar(value="Invoice/Receipt (GI)")
        ttk.Entry(adv, textvariable=self.view_var).grid(row=0, column=3, sticky="ew", padx=6, pady=3)

        ttk.Label(adv, text="เบราว์เซอร์:").grid(row=1, column=0, sticky="w", padx=6, pady=3)
        self.channel_var = tk.StringVar(value="Microsoft Edge (แนะนำ)")
        ttk.Combobox(adv, textvariable=self.channel_var, values=list(CHANNELS.keys()),
                     state="readonly").grid(row=1, column=1, sticky="ew", padx=6, pady=3)

        self.headless_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(adv, text="Headless (ซ่อนเบราว์เซอร์)", variable=self.headless_var)\
            .grid(row=1, column=2, sticky="w", padx=6, pady=3)
        self.session_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(adv, text="จำ session (ข้าม MFA รอบถัดไป)", variable=self.session_var)\
            .grid(row=1, column=3, sticky="w", padx=6, pady=3)
        self.debug_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(adv, text="Debug (เก็บ screenshot/HTML ทุกขั้นไว้ที่ <โฟลเดอร์ปลายทาง>\\_debug)",
                        variable=self.debug_var)\
            .grid(row=2, column=0, columnspan=4, sticky="w", padx=6, pady=3)
        r += 1

        # --- Run / Stop ---
        btns = ttk.Frame(frm)
        btns.grid(row=r, column=0, columnspan=3, sticky="ew", pady=(8, 2))
        self.run_btn = ttk.Button(btns, text="▶  เริ่มดาวน์โหลด", command=self.start)
        self.run_btn.pack(side="left", padx=4)
        self.stop_btn = ttk.Button(btns, text="■  หยุด", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=4)
        self.open_btn = ttk.Button(btns, text="เปิดโฟลเดอร์ปลายทาง", command=self._open_folder)
        self.open_btn.pack(side="left", padx=4)
        r += 1

        # --- Progress ---
        prog = ttk.Frame(self.root, padding=(12, 0))
        prog.pack(fill="x")
        self.progress = ttk.Progressbar(prog, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True)
        self.prog_var = tk.StringVar(value="พร้อมทำงาน")
        ttk.Label(prog, textvariable=self.prog_var).pack(side="left", padx=10)

        # --- Log ---
        logf = ttk.Frame(self.root, padding=12)
        logf.pack(fill="both", expand=True)
        self.log = scrolledtext.ScrolledText(logf, font=("Consolas", 10),
                                             bg="#1e1e1e", fg="#d4d4d4",
                                             insertbackground="white")
        self.log.pack(fill="both", expand=True)

        self._toggle_src()

    # -------------------------------------------------------------- helpers --
    def _toggle_src(self):
        excel = self.src_var.get() == "excel"
        state_e = "normal" if excel else "disabled"
        self.excel_entry.configure(state=state_e)
        self.excel_btn.configure(state=state_e)
        self.manual_text.configure(state="disabled" if excel else "normal")

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="เลือกไฟล์ Excel",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if path:
            self.excel_var.set(path)

    def _browse_folder(self):
        path = filedialog.askdirectory(title="เลือกโฟลเดอร์ปลายทาง")
        if path:
            self.dl_var.set(path)

    def _open_folder(self):
        path = self.dl_var.get()
        if path and os.path.isdir(path):
            os.startfile(path)  # Windows
        else:
            messagebox.showinfo("ยังไม่มีโฟลเดอร์", "ยังไม่มีโฟลเดอร์ปลายทาง (จะถูกสร้างตอนรัน)")

    def _log(self, text, tag=None):
        self.log.insert("end", text, tag)
        self.log.see("end")

    # ----------------------------------------------------------- run / stop --
    def start(self):
        if self.worker and self.worker.is_alive():
            return

        url = self.url_var.get().strip()
        email = self.email_var.get().strip()
        pwd = self.pwd_var.get()
        if not url or not email or not pwd:
            messagebox.showwarning("ข้อมูลไม่ครบ", "กรุณากรอก URL, Email และ Password")
            return

        # เตรียมรายการ invoice
        invoice_list, excel_file = None, None
        if self.src_var.get() == "excel":
            excel_file = self.excel_var.get().strip()
            if not excel_file or not os.path.isfile(excel_file):
                messagebox.showwarning("ไม่พบไฟล์", "กรุณาเลือกไฟล์ Excel ที่ถูกต้อง")
                return
        else:
            raw = self.manual_text.get("1.0", "end").strip()
            invoice_list = [ln.strip() for ln in raw.splitlines() if ln.strip()]
            if not invoice_list:
                messagebox.showwarning("ไม่มีข้อมูล", "กรุณาพิมพ์เลขที่ Invoice อย่างน้อย 1 รายการ")
                return

        self._save_settings()
        self.stop_event.clear()
        self.log.delete("1.0", "end")
        self._log(f"InvoiceBot v{__version__}\n")
        self.progress.configure(value=0, maximum=100)
        self.prog_var.set("กำลังเริ่ม…")
        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")

        cfg = dict(
            url=url, email=email, pwd=pwd,
            company=self.company_var.get().strip() or "gi",
            menu_item=self.menu_var.get().strip() or "CustInvoiceJournal",
            view_option=self.view_var.get().strip() or "Invoice/Receipt (GI)",
            invoice_column=self.col_var.get().strip() or "InvoiceNumber",
            download_dir=self.dl_var.get().strip(),
            channel=CHANNELS.get(self.channel_var.get(), "msedge"),
            headless=self.headless_var.get(),
            use_session=self.session_var.get(),
            debug=self.debug_var.get(),
            excel_file=excel_file, invoice_list=invoice_list,
        )
        self.worker = threading.Thread(target=self._run_worker, args=(cfg,), daemon=True)
        self.worker.start()

    def stop(self):
        self.stop_event.set()
        self.prog_var.set("กำลังหยุด… (จะหยุดหลังใบปัจจุบัน)")
        self._log("\n🛑 ผู้ใช้สั่งหยุด — จะหยุดหลังประมวลผลใบปัจจุบันเสร็จ\n")

    def _on_progress(self, done, total, inv, ok):
        self.queue.put(("progress", done, total))

    def _run_worker(self, cfg):
        old_stdout, old_stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _QueueWriter(self.queue)
        try:
            bot = D365InvoiceBot(
                base_url=cfg["url"], email=cfg["email"], password=cfg["pwd"],
                company=cfg["company"], menu_item=cfg["menu_item"],
                view_option=cfg["view_option"], invoice_column=cfg["invoice_column"],
                download_dir=cfg["download_dir"], channel=cfg["channel"],
                headless=cfg["headless"], slow_mo=600, close_delay=2,
                debug=cfg["debug"],
                auth_state_path=AUTH_STATE_FILE if cfg["use_session"] else None,
                stop_event=self.stop_event, on_progress=self._on_progress,
            )
            result = bot.run_flow(excel_file=cfg["excel_file"],
                                  invoice_list=cfg["invoice_list"])
            self.queue.put(("done", result))
        except Exception:
            self.queue.put(("log", "\n❌ เกิดข้อผิดพลาดร้ายแรง:\n" + traceback.format_exc()))
            self.queue.put(("done", None))
        finally:
            sys.stdout, sys.stderr = old_stdout, old_stderr

    # ------------------------------------------------------------- queue UI --
    def _drain_queue(self):
        try:
            while True:
                kind, *rest = self.queue.get_nowait()
                if kind == "log":
                    self._log(rest[0])
                elif kind == "progress":
                    done, total = rest
                    self.progress.configure(maximum=max(total, 1), value=done)
                    self.prog_var.set(f"{done}/{total} ใบ")
                elif kind == "done":
                    self._finish(rest[0])
        except queue.Empty:
            pass
        self.root.after(80, self._drain_queue)

    def _finish(self, result):
        self.run_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        if result:
            n_ok, n_fail = len(result["success"]), len(result["fail"])
            self.prog_var.set(f"เสร็จสิ้น: สำเร็จ {n_ok} ใบ, ล้มเหลว {n_fail} ใบ")
            msg = f"ดาวน์โหลดสำเร็จ {n_ok} ใบ\nล้มเหลว {n_fail} ใบ"
            if result["fail"]:
                msg += f"\n\nไม่สำเร็จ: {', '.join(result['fail'])}"
            msg += f"\n\nโฟลเดอร์: {result['download_dir']}"
            messagebox.showinfo("เสร็จสิ้น", msg)
        else:
            self.prog_var.set("หยุด/ผิดพลาด")

    # -------------------------------------------------------------- settings --
    def _load_settings(self):
        # ค่าเริ่มต้นจาก .env
        self.url_var.set(os.getenv("D365_URL", ""))
        self.email_var.set(os.getenv("USER_EMAIL", ""))
        self.pwd_var.set(os.getenv("USER_PASSWORD", ""))
        self.company_var.set(os.getenv("D365_COMPANY", "gi"))
        # ทับด้วยค่าที่เคยบันทึก (ยกเว้นรหัสผ่าน)
        try:
            with open(SETTINGS_FILE, encoding="utf-8") as f:
                s = json.load(f)
            self.url_var.set(s.get("url") or self.url_var.get())
            self.email_var.set(s.get("email") or self.email_var.get())
            self.company_var.set(s.get("company") or self.company_var.get())
            self.excel_var.set(s.get("excel", ""))
            self.col_var.set(s.get("column", "InvoiceNumber"))
            self.dl_var.set(s.get("download_dir") or self.dl_var.get())
            self.menu_var.set(s.get("menu_item", "CustInvoiceJournal"))
            self.view_var.set(s.get("view_option", "Invoice/Receipt (GI)"))
            self.channel_var.set(s.get("channel_label", self.channel_var.get()))
            self.headless_var.set(s.get("headless", False))
            self.session_var.set(s.get("use_session", True))
            self.debug_var.set(s.get("debug", False))
        except Exception:
            pass

    def _save_settings(self):
        try:
            data = {
                "url": self.url_var.get(), "email": self.email_var.get(),
                "company": self.company_var.get(), "excel": self.excel_var.get(),
                "column": self.col_var.get(), "download_dir": self.dl_var.get(),
                "menu_item": self.menu_var.get(), "view_option": self.view_var.get(),
                "channel_label": self.channel_var.get(),
                "headless": self.headless_var.get(),
                "use_session": self.session_var.get(),
                "debug": self.debug_var.get(),
            }  # หมายเหตุ: ไม่บันทึกรหัสผ่านลงไฟล์เพื่อความปลอดภัย
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno("ยังทำงานอยู่", "บอทยังทำงานอยู่ ต้องการปิดเลยหรือไม่?"):
                return
            self.stop_event.set()
        self.root.destroy()


def _selftest():
    """
    ทดสอบว่า Playwright launch เบราว์เซอร์ได้จริงจากภายใน .exe หรือไม่
    เรียกด้วย:  InvoiceBot.exe --selftest
    ผลลัพธ์เขียนลง selftest_result.txt ข้างตัว .exe
    """
    out = os.path.join(app_dir(), "selftest_result.txt")
    lines = []
    try:
        from playwright.sync_api import sync_playwright
        lines.append(f"InvoiceBot v{__version__}")
        lines.append("import playwright: OK")
        with sync_playwright() as p:
            for ch in ("msedge", "chrome", None):
                try:
                    b = p.chromium.launch(headless=True, channel=ch) if ch \
                        else p.chromium.launch(headless=True)
                    pg = b.new_page(); pg.goto("about:blank")
                    b.close()
                    lines.append(f"launch channel={ch or 'chromium'}: OK")
                except Exception as e:
                    lines.append(f"launch channel={ch or 'chromium'}: FAIL — {e}")
        lines.append("SELFTEST DONE")
        code = 0
    except Exception:
        lines.append("FATAL:\n" + traceback.format_exc())
        code = 1
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return code


def main():
    if "--selftest" in sys.argv:
        sys.exit(_selftest())
    root = tk.Tk()
    InvoiceBotUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
