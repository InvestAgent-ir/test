import importlib.util
from pathlib import Path
import io
import sys
import threading
import traceback
import tkinter as tk
from contextlib import redirect_stdout, redirect_stderr
from tkinter import ttk, messagebox


# ============================================================
# تنظیمات
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

# نام فایل‌های فعلی شما
FINANCIAL_SCRIPT = BASE_DIR / "fs.py"   # N-10
MONTHLY_SCRIPT = BASE_DIR / "ma.py"       # N-30
DIVIDEND_SCRIPT = BASE_DIR / "dr.py"   # N-52
UPDATER_SCRIPT = BASE_DIR / "stock_updater.py"
FORWARD_CALCULATOR_SCRIPT = BASE_DIR / "forward_calculator.py"

# مسیر اسکریپت به‌روزرسانی پرتفو
PORTFOLIO_UPDATER_SCRIPT = Path(r"E:\Trading\Investments\portfolio_updater.py")


# ============================================================
# اجرای اسکریپت با حفظ حداقل تغییر در فایل‌های فعلی
# ============================================================

def load_module(script_path: Path, module_name: str):
    if not script_path.exists():
        raise FileNotFoundError(f"فایل پیدا نشد:\n{script_path}")

    spec = importlib.util.spec_from_file_location(module_name, script_path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"امکان بارگذاری فایل وجود ندارد:\n{script_path}")

    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


def run_module_main(script_path: Path, module_name: str, settings=None):
    """
    اسکریپت را در همان Process اجرا می‌کند و قبل از main()
    فقط متغیرهای تنظیماتی لازم را تغییر می‌دهد.

    بنابراین نیازی نیست منطق اصلی اسکریپت‌های فعلی تغییر کند.
    """
    module = load_module(script_path, module_name)

    if settings:
        for key, value in settings.items():
            if hasattr(module, key):
                setattr(module, key, value)

    if not hasattr(module, "main"):
        raise RuntimeError(f"تابع main() در {script_path.name} پیدا نشد.")

    module.main()


# ============================================================
# رابط کاربری
# ============================================================

class CodalManagerApp(tk.Tk):

    def __init__(self):
        super().__init__()

        self.title("مدیریت گزارش‌های کدال")
        self.geometry("900x700")
        self.minsize(760, 580)

        self.running = False

        self.mode = tk.StringVar(value="auto")
        self.symbols = tk.StringVar()
        self.from_date = tk.StringVar(value="1405/01/01")
        self.to_date = tk.StringVar(value="1405/12/29")

        self._build_ui()

    # --------------------------------------------------------
    # UI
    # --------------------------------------------------------

    def _build_ui(self):

        main = ttk.Frame(self, padding=15)
        main.pack(fill="both", expand=True)

        title = ttk.Label(
            main,
            text="مدیریت گزارش‌های کدال",
            font=("Tahoma", 16, "bold")
        )
        title.pack(anchor="e", pady=(0, 12))

        # ---------- تنظیمات گزارش‌ها ----------
        settings_frame = ttk.LabelFrame(
            main,
            text="تنظیمات دریافت گزارش‌ها",
            padding=12
        )
        settings_frame.pack(fill="x", pady=(0, 12))

        # حالت
        ttk.Label(
            settings_frame,
            text="حالت اجرا:"
        ).grid(row=0, column=0, sticky="e", padx=5, pady=5)

        ttk.Radiobutton(
            settings_frame,
            text="خودکار",
            variable=self.mode,
            value="auto",
            command=self._update_mode
        ).grid(row=0, column=1, sticky="e", padx=5)

        ttk.Radiobutton(
            settings_frame,
            text="دستی",
            variable=self.mode,
            value="manual",
            command=self._update_mode
        ).grid(row=0, column=2, sticky="e", padx=5)

        # نمادها
        ttk.Label(
            settings_frame,
            text="نمادها:"
        ).grid(row=1, column=0, sticky="e", padx=5, pady=5)

        self.symbol_entry = ttk.Entry(
            settings_frame,
            textvariable=self.symbols,
            justify="right"
        )
        self.symbol_entry.grid(
            row=1,
            column=1,
            columnspan=3,
            sticky="ew",
            padx=5,
            pady=5
        )

        ttk.Label(
            settings_frame,
            text="مثال: فملی، فولاد، شپنا (با کاما، ؛ یا Enter)"
        ).grid(
            row=1,
            column=4,
            sticky="w",
            padx=5
        )

        # تاریخ شروع
        ttk.Label(
            settings_frame,
            text="از تاریخ:"
        ).grid(row=2, column=0, sticky="e", padx=5, pady=5)

        self.from_entry = ttk.Entry(
            settings_frame,
            textvariable=self.from_date,
            width=18,
            justify="center"
        )
        self.from_entry.grid(row=2, column=1, sticky="w", padx=5)

        # تاریخ پایان
        ttk.Label(
            settings_frame,
            text="تا تاریخ:"
        ).grid(row=2, column=2, sticky="e", padx=5)

        self.to_entry = ttk.Entry(
            settings_frame,
            textvariable=self.to_date,
            width=18,
            justify="center"
        )
        self.to_entry.grid(row=2, column=3, sticky="w", padx=5)

        settings_frame.columnconfigure(3, weight=1)

        # توضیح حالت خودکار
        self.mode_hint = ttk.Label(
            settings_frame,
            text="در حالت خودکار، هر اسکریپت تاریخ آخرین گزارش موجود را مبنا قرار می‌دهد.",
            foreground="#666666"
        )
        self.mode_hint.grid(
            row=3,
            column=0,
            columnspan=5,
            sticky="e",
            padx=5,
            pady=(5, 0)
        )

        # ---------- عملیات ----------
        actions = ttk.LabelFrame(
            main,
            text="عملیات",
            padding=12
        )
        actions.pack(fill="x", pady=(0, 12))

        self.update_button = ttk.Button(
            actions,
            text="به‌روزرسانی قیمت و اطلاعات",
            command=self.start_update
        )
        self.update_button.pack(
            side="right",
            fill="x",
            expand=True,
            padx=5,
            ipady=8
        )

        self.portfolio_button = ttk.Button(
            actions,
            text="به‌روزرسانی پرتفو",
            command=self.start_portfolio_update
        )
        self.portfolio_button.pack(
            side="right",
            fill="x",
            expand=True,
            padx=5,
            ipady=8
        )

        self.forward_button = ttk.Button(
            actions,
            text="محاسبه EPS و P/E Forward",
            command=self.start_forward_calculation
        )
        self.forward_button.pack(
            side="right",
            fill="x",
            expand=True,
            padx=5,
            ipady=8
        )

        self.reports_button = ttk.Button(
            actions,
            text="دریافت و پردازش گزارش‌ها",
            command=self.start_reports
        )
        self.reports_button.pack(
            side="right",
            fill="x",
            expand=True,
            padx=5,
            ipady=8
        )

        self.rebuild_button = ttk.Button(
            actions,
            text="بازسازی اطلاعات",
            command=self.start_rebuild
        )
        self.rebuild_button.pack(
            side="right",
            fill="x",
            expand=True,
            padx=5,
            ipady=8
        )

        # ---------- لاگ ----------
        log_frame = ttk.LabelFrame(
            main,
            text="گزارش اجرا",
            padding=8
        )
        log_frame.pack(fill="both", expand=True)

        self.log_text = tk.Text(
            log_frame,
            wrap="word",
            font=("Consolas", 10),
            state="disabled"
        )
        self.log_text.pack(
            side="left",
            fill="both",
            expand=True
        )

        scrollbar = ttk.Scrollbar(
            log_frame,
            orient="vertical",
            command=self.log_text.yview
        )
        scrollbar.pack(side="right", fill="y")

        self.log_text.configure(yscrollcommand=scrollbar.set)

        self.status = ttk.Label(
            main,
            text="آماده",
            anchor="e"
        )
        self.status.pack(fill="x", pady=(8, 0))

        self._update_mode()

    # --------------------------------------------------------
    # حالت اجرا
    # --------------------------------------------------------

    def _update_mode(self):
        manual = self.mode.get() == "manual"

        state = "normal" if manual else "disabled"

        self.symbol_entry.configure(state=state)
        self.from_entry.configure(state=state)
        self.to_entry.configure(state=state)

        if manual:
            self.mode_hint.configure(
                text="در حالت دستی، نمادها و بازه تاریخ فقط برای همین اجرای گزارش‌ها استفاده می‌شوند."
            )
        else:
            self.mode_hint.configure(
                text="در حالت خودکار، هر اسکریپت تاریخ آخرین گزارش موجود را مبنا قرار می‌دهد."
            )

    # --------------------------------------------------------
    # لاگ
    # --------------------------------------------------------

    def append_log(self, text):
        self.after(0, self._append_log_ui, text)

    def _append_log_ui(self, text):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", text)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    # --------------------------------------------------------
    # وضعیت دکمه‌ها
    # --------------------------------------------------------

    def set_running(self, running, title="آماده"):
        self.running = running

        state = "disabled" if running else "normal"

        self.update_button.configure(state=state)
        self.portfolio_button.configure(state=state)
        self.forward_button.configure(state=state)
        self.reports_button.configure(state=state)
        self.rebuild_button.configure(state=state)

        self.status.configure(text=title)

    # --------------------------------------------------------
    # تنظیمات حالت دستی
    # --------------------------------------------------------

    @staticmethod
    def normalize_symbol(symbol):
        """استانداردسازی نماد قبل از ارسال به API کدال."""
        if symbol is None:
            return ""

        symbol = str(symbol).strip()

        # حروف عربی/فارسی
        symbol = (
            symbol.replace("ي", "ی")
                  .replace("ى", "ی")
                  .replace("ك", "ک")
                  .replace("ۀ", "ه")
                  .replace("ة", "ه")
        )

        # فاصله و نیم‌فاصله و کاراکترهای نامرئی
        symbol = (
            symbol.replace("\u200c", " ")
                  .replace("\u200d", "")
                  .replace("\ufeff", "")
                  .replace("\u00a0", " ")
        )

        # اعداد فارسی/عربی -> انگلیسی
        symbol = symbol.translate(
            str.maketrans(
                "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
                "01234567890123456789"
            )
        )

        # فاصله‌های اضافی
        return " ".join(symbol.split()).strip()

    @classmethod
    def parse_symbols(cls, raw_symbols):
        """
        جداکننده‌های رایج را قبول می‌کند: ، , ؛ ; و Enter.
        همچنین نمادهای تکراری را حذف می‌کند.
        """
        if not raw_symbols:
            return []

        normalized = (
            raw_symbols.replace("،", ",")
                      .replace("؛", ",")
                      .replace(";", ",")
                      .replace("\t", ",")
                      .replace("\n", ",")
                      .replace("\r", ",")
        )

        symbols = []
        for item in normalized.split(","):
            symbol = cls.normalize_symbol(item)
            if symbol:
                symbols.append(symbol)

        return list(dict.fromkeys(symbols))

    def get_report_settings(self):
        if self.mode.get() == "auto":
            return {
                "MANUAL_SYMBOLS": None,
            }

        raw_symbols = self.symbols.get().strip()

        if not raw_symbols:
            raise ValueError("در حالت دستی حداقل یک نماد وارد کنید.")

        symbols = self.parse_symbols(raw_symbols)

        if not symbols:
            raise ValueError("نماد معتبری وارد نشده است.")

        from_date = self.from_date.get().strip()
        to_date = self.to_date.get().strip()

        if not from_date or not to_date:
            raise ValueError("تاریخ شروع و پایان را وارد کنید.")

        return {
            "MANUAL_SYMBOLS": symbols,
            "MANUAL_FROM_JDATE": from_date,
            "MANUAL_TO_JDATE": to_date,
            "MANUAL_FROM_DATE": from_date,
            "MANUAL_TO_DATE": to_date,
        }

    # --------------------------------------------------------
    # اجرای مشترک در Thread
    # --------------------------------------------------------

    def execute_async(self, title, target):
        if self.running:
            return

        try:
            self.clear_log()
        except Exception:
            pass

        self.set_running(True, f"{title} ...")

        thread = threading.Thread(
            target=self._worker,
            args=(title, target),
            daemon=True
        )
        thread.start()

    class LiveLogStream:
        """استریم ساده‌ای که هر خروجی print را بلافاصله به لاگ GUI می‌فرستد."""

        def __init__(self, write_callback):
            self.write_callback = write_callback

        def write(self, text):
            if text:
                self.write_callback(text)

        def flush(self):
            pass

        def isatty(self):
            return False

    def _worker(self, title, target):
        # برخلاف StringIO، خروجی در حافظه جمع نمی‌شود.
        # هر print از اسکریپت‌ها بلافاصله به TextBox منتقل می‌شود.
        live_stream = self.LiveLogStream(self.append_log)

        try:
            self.append_log("=" * 80 + "\n")
            self.append_log(f"{title}\n")
            self.append_log("=" * 80 + "\n\n")

            with redirect_stdout(live_stream), redirect_stderr(live_stream):
                target()

            self.append_log("\n" + "=" * 80 + "\n")
            self.append_log(f"{title} با موفقیت پایان یافت.\n")
            self.append_log("=" * 80 + "\n")

            self.after(
                0,
                lambda: self.set_running(False, "با موفقیت تمام شد")
            )

        except SystemExit as exc:
            # updater.py در بعضی شرایط SystemExit می‌کند.
            if exc.code in (None, 0):
                self.append_log("\nاجرای اسکریپت پایان یافت.\n")
                self.after(
                    0,
                    lambda: self.set_running(False, "با موفقیت تمام شد")
                )
            else:
                self.append_log(
                    f"\nاجرای اسکریپت با کد {exc.code} متوقف شد.\n"
                )
                self.after(
                    0,
                    lambda: self.set_running(False, "خطا در اجرا")
                )

        except Exception:
            error_text = traceback.format_exc()
            self.append_log("\n" + error_text)

            self.after(
                0,
                lambda: self.set_running(False, "خطا در اجرا")
            )

    # --------------------------------------------------------
    # دکمه 1: updater.py
    # --------------------------------------------------------

    def start_update(self):
        self.execute_async(
            "به‌روزرسانی قیمت و اطلاعات",
            self.run_update
        )

    def run_update(self):
        run_module_main(
            UPDATER_SCRIPT,
            "codal_updater",
        )

    # --------------------------------------------------------
    # دکمه: به‌روزرسانی پرتفو
    # --------------------------------------------------------

    def start_portfolio_update(self):
        if not PORTFOLIO_UPDATER_SCRIPT.exists():
            messagebox.showerror(
                "فایل پیدا نشد",
                "فایل اسکریپت به‌روزرسانی پرتفو پیدا نشد.\n\n"
                f"مسیر تنظیم‌شده:\n{PORTFOLIO_UPDATER_SCRIPT}\n\n"
                "لطفاً مقدار PORTFOLIO_UPDATER_SCRIPT را در ابتدای "
                "فایل codal_manager.py اصلاح کن."
            )
            return

        self.execute_async(
            "به‌روزرسانی پرتفو",
            self.run_portfolio_update
        )

    def run_portfolio_update(self):
        run_module_main(
            PORTFOLIO_UPDATER_SCRIPT,
            "portfolio_updater",
        )

    # --------------------------------------------------------
    # دکمه: محاسبه EPS Forward و P/E Forward
    # --------------------------------------------------------

    def start_forward_calculation(self):
        if not FORWARD_CALCULATOR_SCRIPT.exists():
            messagebox.showerror(
                "فایل پیدا نشد",
                "فایل محاسبه EPS/P/E Forward پیدا نشد.\n\n"
                f"مسیر مورد انتظار:\n{FORWARD_CALCULATOR_SCRIPT}"
            )
            return

        self.execute_async(
            "محاسبه EPS Forward و P/E Forward",
            self.run_forward_calculation
        )

    def run_forward_calculation(self):
        run_module_main(
            FORWARD_CALCULATOR_SCRIPT,
            "codal_forward_calculator",
        )

    # --------------------------------------------------------
    # دکمه 2: هر سه اسکریپت گزارش‌ها
    # --------------------------------------------------------

    def start_reports(self):
        try:
            settings = self.get_report_settings()
        except Exception as exc:
            messagebox.showerror("خطا", str(exc))
            return

        self.execute_async(
            "دریافت و پردازش گزارش‌های کدال",
            lambda: self.run_reports(settings)
        )

    def run_reports(self, settings):
        # N-10
        self._print_stage("N-10 / صورت‌های مالی")
        run_module_main(
            FINANCIAL_SCRIPT,
            "codal_financial",
            {
                **settings,
                "REBUILD_SUMMARY": False,
            }
        )

        # N-30
        self._print_stage("N-30 / گزارش‌های فعالیت ماهانه")
        run_module_main(
            MONTHLY_SCRIPT,
            "codal_monthly",
            {
                **settings,
                "REBUILD_ONLY": False,
            }
        )

        # N-52
        self._print_stage("N-52 / گزارش‌های سود و مجمع")
        run_module_main(
            DIVIDEND_SCRIPT,
            "codal_dividend",
            {
                **settings,
                "SYNC_FROM_DIVIDEND_ONLY": False,
            }
        )

    # --------------------------------------------------------
    # دکمه 3: بازسازی
    # --------------------------------------------------------

    def start_rebuild(self):
        self.execute_async(
            "بازسازی اطلاعات",
            self.run_rebuild
        )

    def run_rebuild(self):
        # N-10: فقط بازسازی All و Stocks از FinancialStatement
        self._print_stage("بازسازی N-10")
        run_module_main(
            FINANCIAL_SCRIPT,
            "codal_financial_rebuild",
            {
                "MANUAL_SYMBOLS": None,
                "REBUILD_SUMMARY": True,
            }
        )

        # N-30: فقط بازسازی All و Stocks از MonthlyActivity
        self._print_stage("بازسازی N-30")
        run_module_main(
            MONTHLY_SCRIPT,
            "codal_monthly_rebuild",
            {
                "MANUAL_SYMBOLS": None,
                "REBUILD_ONLY": True,
            }
        )

        # N-52: همگام‌سازی Dividend با Stocks و All
        self._print_stage("بازسازی N-52")
        run_module_main(
            DIVIDEND_SCRIPT,
            "codal_dividend_rebuild",
            {
                "MANUAL_SYMBOLS": None,
                "SYNC_FROM_DIVIDEND_ONLY": True,
            }
        )

    # --------------------------------------------------------

    def _print_stage(self, text):
        print("\n")
        print("#" * 80)
        print(text)
        print("#" * 80)


if __name__ == "__main__":
    app = CodalManagerApp()
    app.mainloop()
