import os
import re
import json
import shutil
import datetime
import decimal
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pyodbc
import win32com.client as win32


CONFIG_FILE = os.path.join(os.path.expanduser("~"), ".pipette_pdf_config.json")


def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def save_config(cfg):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/*?:"<>|]', "_", str(name)).strip()


def normalize_excel_value(val):
    """Приводит типы данных из pyodbc/Access к типам, корректно воспринимаемым Excel COM."""
    if val is None:
        return None
    if isinstance(val, decimal.Decimal):
        return float(val)
    if isinstance(val, datetime.datetime):
        return val.replace(tzinfo=None)
    return val


def connect_mdb(mdb_path: str):
    drivers = [
        d for d in pyodbc.drivers()
        if "Access Driver" in d
    ]
    if not drivers:
        raise RuntimeError(
            "В системе не найден ODBC-драйвер Microsoft Access (.mdb).\n"
            "Установите Microsoft Access Database Engine Redistributable."
        )
    driver = sorted(drivers, key=lambda x: "*.accdb" in x, reverse=True)[0]
    conn_str = f"DRIVER={{{driver}}};DBQ={mdb_path};"
    return pyodbc.connect(conn_str)


class PipettePDFApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Формирование протокола ВЛК дозатора (MDB -> PDF)")
        self.geometry("1020x620")
        self.minsize(850, 520)

        self.cfg = load_config()
        self.all_rows = []
        self.filtered_rows = []

        self.mdb_var = tk.StringVar(value=self.cfg.get("mdb_path", ""))
        self.tpl_var = tk.StringVar(value=self.cfg.get("tpl_path", ""))
        self.out_var = tk.StringVar(value=self.cfg.get("out_dir", ""))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self.apply_filter())

        self._build_ui()

        if self.mdb_var.get() and os.path.exists(self.mdb_var.get()):
            self.after(200, self.load_mdb_data)

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # --- 1. Файлы и папка сохранения ---
        top_frame = ttk.LabelFrame(self, text="1. Файлы и папка сохранения")
        top_frame.pack(fill="x", padx=10, pady=8)

        ttk.Label(top_frame, text="База данных (.mdb):").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(top_frame, textvariable=self.mdb_var).grid(row=0, column=1, sticky="ew", **pad)
        ttk.Button(top_frame, text="Выбрать...", command=self.browse_mdb).grid(row=0, column=2, **pad)
        ttk.Button(top_frame, text="Обновить данные", command=self.load_mdb_data).grid(row=0, column=3, **pad)

        ttk.Label(top_frame, text="Шаблон Excel (.xlsm):").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(top_frame, textvariable=self.tpl_var).grid(row=1, column=1, sticky="ew", **pad)
        ttk.Button(top_frame, text="Выбрать...", command=self.browse_tpl).grid(row=1, column=2, **pad)

        ttk.Label(top_frame, text="Папка для PDF:").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(top_frame, textvariable=self.out_var).grid(row=2, column=1, sticky="ew", **pad)
        ttk.Button(top_frame, text="Выбрать...", command=self.browse_out).grid(row=2, column=2, **pad)

        top_frame.columnconfigure(1, weight=1)

        # --- 2. Поиск и таблица ---
        mid_frame = ttk.LabelFrame(self, text="2. Выберите один протокол из таблицы TestData")
        mid_frame.pack(fill="both", expand=True, padx=10, pady=4)

        search_bar = ttk.Frame(mid_frame)
        search_bar.pack(fill="x", padx=8, pady=6)
        ttk.Label(search_bar, text="Поиск (№ теста, серийный №, модель, оператор):").pack(side="left")
        ttk.Entry(search_bar, textvariable=self.search_var, width=40).pack(side="left", padx=8)
        self.count_label = ttk.Label(search_bar, text="Записей: 0")
        self.count_label.pack(side="right")

        columns = ("Test_No", "Test_Date", "Manufacturer", "Model", "Serial", "Operator", "Judgment")
        self.tree = ttk.Treeview(mid_frame, columns=columns, show="headings", selectmode="browse")

        headers = {
            "Test_No": ("№ теста", 110),
            "Test_Date": ("Дата", 130),
            "Manufacturer": ("Производитель", 140),
            "Model": ("Модель", 140),
            "Serial": ("Серийный №", 130),
            "Operator": ("Оператор", 140),
            "Judgment": ("Статус в БД", 100),
        }
        for col, (title, width) in headers.items():
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, anchor="w")

        vsb = ttk.Scrollbar(mid_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=(0, 8))
        vsb.pack(side="right", fill="y", padx=(0, 8), pady=(0, 8))

        self.tree.bind("<Double-1>", lambda e: self.generate_pdf())

        # --- Нижняя панель ---
        bot_frame = ttk.Frame(self)
        bot_frame.pack(fill="x", padx=10, pady=8)

        self.status_label = ttk.Label(bot_frame, text="Готово к работе.", foreground="#333333")
        self.status_label.pack(side="left")

        self.open_after_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            bot_frame,
            text="Открыть PDF после создания",
            variable=self.open_after_var
        ).pack(side="right", padx=12)

        self.gen_btn = ttk.Button(
            bot_frame,
            text="Сформировать PDF для выбранного протокола",
            command=self.generate_pdf
        )
        self.gen_btn.pack(side="right")

    def browse_mdb(self):
        path = filedialog.askopenfilename(
            title="Выберите базу данных Access (.mdb)",
            filetypes=[("Access Database", "*.mdb *.accdb"), ("Все файлы", "*.*")]
        )
        if path:
            self.mdb_var.set(path)
            if not self.out_var.get():
                self.out_var.set(os.path.dirname(path))
            self._save_paths()
            self.load_mdb_data()

    def browse_tpl(self):
        path = filedialog.askopenfilename(
            title="Выберите шаблон протокола (.xlsm)",
            filetypes=[("Excel с макросами", "*.xlsm"), ("Excel", "*.xlsx"), ("Все файлы", "*.*")]
        )
        if path:
            self.tpl_var.set(path)
            self._save_paths()

    def browse_out(self):
        path = filedialog.askdirectory(title="Выберите папку для сохранения PDF")
        if path:
            self.out_var.set(path)
            self._save_paths()

    def _save_paths(self):
        self.cfg["mdb_path"] = self.mdb_var.get()
        self.cfg["tpl_path"] = self.tpl_var.get()
        self.cfg["out_dir"] = self.out_var.get()
        save_config(self.cfg)

    def load_mdb_data(self):
        mdb_path = self.mdb_var.get().strip()
        if not mdb_path or not os.path.exists(mdb_path):
            messagebox.showwarning("Файл не найден", "Укажите существующий файл базы данных .mdb")
            return

        self.status_label.config(text="Чтение базы данных .mdb...")
        self.update_idletasks()

        try:
            conn = connect_mdb(mdb_path)
            cur = conn.cursor()

            tables = [row.table_name for row in cur.tables(tableType="TABLE")]
            target_table = next((t for t in tables if t.lower() == "testdata"), None)
            if not target_table:
                raise RuntimeError(f"Таблица 'TestData' не найдена в базе. Доступные таблицы: {', '.join(tables)}")

            cur.execute(f"SELECT * FROM [{target_table}]")
            col_names = [desc[0] for desc in cur.description]
            raw_rows = cur.fetchall()
            conn.close()

            self.all_rows = [
                {col_names[i]: r[i] for i in range(len(col_names))}
                for r in raw_rows
            ]

            self.all_rows.sort(
                key=lambda d: (str(d.get("ID") or ""), str(d.get("Test_Date") or "")),
                reverse=True
            )

            self.apply_filter()
            self.status_label.config(text=f"Загружено записей из TestData: {len(self.all_rows)}")
        except Exception as e:
            self.status_label.config(text="Ошибка чтения .mdb")
            messagebox.showerror("Ошибка базы данных", str(e))

    def apply_filter(self):
        query = self.search_var.get().strip().lower()
        self.tree.delete(*self.tree.get_children())
        self.filtered_rows = []

        for row in self.all_rows:
            test_no = str(row.get("Test_No") or "")
            raw_date = row.get("Test_Date")
            if isinstance(raw_date, (datetime.datetime, datetime.date)):
                test_date = raw_date.strftime("%d.%m.%Y %H:%M") if isinstance(raw_date, datetime.datetime) else raw_date.strftime("%d.%m.%Y")
            else:
                test_date = str(raw_date or "")

            manuf = str(row.get("Pipette_Manufacturer") or "")
            model = str(row.get("Pipette_Model") or "")
            serial = str(row.get("Pipette_Serial_Number") or "")
            oper = str(row.get("Operator") or "")
            judg = str(row.get("Total_Judgment") or "")

            haystack = f"{test_no} {test_date} {manuf} {model} {serial} {oper}".lower()
            if query and query not in haystack:
                continue

            idx = len(self.filtered_rows)
            self.filtered_rows.append(row)
            self.tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(test_no, test_date, manuf, model, serial, oper, judg)
            )

        self.count_label.config(text=f"Показано записей: {len(self.filtered_rows)} из {len(self.all_rows)}")

    def generate_pdf(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Выбор записи", "Выберите одну строку протокола в таблице.")
            return

        tpl_path = os.path.abspath(self.tpl_var.get().strip())
        if not tpl_path or not os.path.exists(tpl_path):
            messagebox.showwarning("Шаблон не найден", "Укажите путь к файлу шаблона .xlsm")
            return

        out_dir = os.path.abspath(self.out_var.get().strip() or os.path.dirname(tpl_path))
        os.makedirs(out_dir, exist_ok=True)

        row_data = self.filtered_rows[int(sel[0])]
        test_no = sanitize_filename(row_data.get("Test_No") or "без_номера")
        serial = sanitize_filename(row_data.get("Pipette_Serial_Number") or "")
        pdf_name = f"Протокол_{test_no}_{serial}.pdf" if serial else f"Протокол_{test_no}.pdf"
        pdf_path = os.path.abspath(os.path.join(out_dir, pdf_name))

        self.gen_btn.config(state="disabled")
        self.status_label.config(text=f"Формирование {pdf_name}...")
        self.update_idletasks()

        tmp_xlsm = os.path.join(out_dir, f"~tmp_protocol_{os.getpid()}.xlsm")

        excel = None
        wb_com = None
        try:
            shutil.copy2(tpl_path, tmp_xlsm)
            os.chmod(tmp_xlsm, 0o666)

            excel = win32.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            try:
                excel.AutomationSecurity = 3
            except Exception:
                pass

            wb_com = excel.Workbooks.Open(
                Filename=tmp_xlsm,
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True
            )

            # Ищем лист с таблицей TestData среди всех листов книги (включая скрытые)
            ws_data = None
            header_row_idx = None
            sheet_names = [wb_com.Worksheets(i).Name for i in range(1, wb_com.Worksheets.Count + 1)]

            for i in range(1, wb_com.Worksheets.Count + 1):
                ws_cand = wb_com.Worksheets(i)
                # Проверяем первые 15 строк и первые 250 столбцов
                vals_2d = ws_cand.Range(ws_cand.Cells(1, 1), ws_cand.Cells(15, 250)).Value
                if not vals_2d:
                    continue
                for r_i, row_vals in enumerate(vals_2d, start=1):
                    cleaned = {str(v).strip() for v in row_vals if v is not None}
                    if "Test_No" in cleaned or "Test_Date" in cleaned or "Pipette_Serial_Number" in cleaned:
                        ws_data = ws_cand
                        header_row_idx = r_i
                        break
                if ws_data is not None:
                    break

            if ws_data is None:
                raise RuntimeError(
                    f"Не удалось найти лист с заголовками Test_No / Test_Date в шаблоне.\n"
                    f"Листы в книге: {', '.join(sheet_names)}"
                )

            # Считываем всю строку заголовков за 1 COM-вызов (быстро)
            headers_row = ws_data.Range(
                ws_data.Cells(header_row_idx, 1),
                ws_data.Cells(header_row_idx, 250)
            ).Value[0]

            mdb_lower = {k.lower(): normalize_excel_value(v) for k, v in row_data.items()}

            # Строка для вставки данных: по формулам шаблона это строка 3 (или сразу под заголовками, если они ниже 2-й)
            target_row = 3 if header_row_idx <= 2 else (header_row_idx + 1)

            row_values_to_write = []
            matched_count = 0
            for col_header in headers_row:
                if col_header is not None and str(col_header).strip().lower() in mdb_lower:
                    row_values_to_write.append(mdb_lower[str(col_header).strip().lower()])
                    matched_count += 1
                else:
                    # Сохраняем текущее значение ячейки (на случай, если в строке 3 есть вспомогательные формулы)
                    row_values_to_write.append(None)

            if matched_count == 0:
                raise RuntimeError(
                    f"Найден лист '{ws_data.Name}' (строка заголовков {header_row_idx}), "
                    f"но ни один столбец не совпал с полями MDB."
                )

            # Записываем значения в target_row, не затирая столбцы с формулами, которых нет в MDB
            for col_idx, val in enumerate(row_values_to_write, start=1):
                if headers_row[col_idx - 1] is not None and str(headers_row[col_idx - 1]).strip().lower() in mdb_lower:
                    ws_data.Cells(target_row, col_idx).Value = val

            # Принудительно пересчитываем все формулы книги
            excel.CalculateFullRebuild()

            # Находим первый видимый лист с протоколом (обычно Лист 1)
            ws_protocol = wb_com.Worksheets(1)
            ws_protocol.ExportAsFixedFormat(
                Type=0,
                Filename=pdf_path,
                Quality=0,
                IncludeDocProperties=True,
                IgnorePrintAreas=False,
                OpenAfterPublish=False
            )

            wb_com.Close(SaveChanges=False)
            wb_com = None
            excel.Quit()
            excel = None

            self.status_label.config(text=f"Готово ({matched_count} полей): {pdf_name}")

            if self.open_after_var.get() and os.path.exists(pdf_path):
                os.startfile(pdf_path)
            else:
                messagebox.showinfo("Успешно", f"Протокол сохранён ({matched_count} полей):\n{pdf_path}")

        except Exception as e:
            self.status_label.config(text="Ошибка при генерации PDF")
            messagebox.showerror("Ошибка формирования PDF", str(e))
        finally:
            try:
                if wb_com is not None:
                    wb_com.Close(SaveChanges=False)
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass
            if os.path.exists(tmp_xlsm):
                try:
                    os.remove(tmp_xlsm)
                except Exception:
                    pass
            self.gen_btn.config(state="normal")


if __name__ == "__main__":
    app = PipettePDFApp()
    app.mainloop()