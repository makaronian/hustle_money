import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation

try:
    import openpyxl
except ImportError:
    openpyxl = None


@dataclass(frozen=True)
class Record:
    date_str: str
    record_type: str
    category: str
    amount: Decimal


class FinanceDiaryApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Finance Diary - Test")
        self.root.geometry("860x520")
        self.records: list[Record] = []
        self.record_keys: set[tuple[str, str, str, Decimal]] = set()

        self.type_var = tk.StringVar(value="Расход")
        self.category_var = tk.StringVar()
        self.amount_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Готово. Добавьте запись или импортируйте Excel.")

        self._build_ui()

    def _build_ui(self) -> None:
        main = ttk.Frame(self.root, padding=12)
        main.pack(fill=tk.BOTH, expand=True)

        form = ttk.LabelFrame(main, text="Новая запись", padding=12)
        form.pack(fill=tk.X)

        ttk.Label(form, text="Тип:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=6)
        type_combo = ttk.Combobox(
            form,
            textvariable=self.type_var,
            values=["Расход", "Доход"],
            state="readonly",
            width=18,
        )
        type_combo.grid(row=0, column=1, sticky="w", pady=6)

        ttk.Label(form, text="Категория:").grid(row=0, column=2, sticky="w", padx=(16, 8), pady=6)
        ttk.Entry(form, textvariable=self.category_var, width=28).grid(row=0, column=3, sticky="w", pady=6)

        ttk.Label(form, text="Сумма:").grid(row=0, column=4, sticky="w", padx=(16, 8), pady=6)
        ttk.Entry(form, textvariable=self.amount_var, width=16).grid(row=0, column=5, sticky="w", pady=6)

        ttk.Button(form, text="Сохранить", command=self.add_manual_record).grid(row=0, column=6, padx=(16, 0), pady=6)
        ttk.Button(form, text="Импорт .xlsx", command=self.import_xlsx).grid(row=0, column=7, padx=(8, 0), pady=6)

        for col in range(8):
            form.grid_columnconfigure(col, weight=1 if col in (3,) else 0)

        table_frame = ttk.Frame(main, padding=(0, 12, 0, 0))
        table_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("date", "type", "category", "amount")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=14)
        self.tree.heading("date", text="Дата")
        self.tree.heading("type", text="Тип")
        self.tree.heading("category", text="Категория")
        self.tree.heading("amount", text="Сумма")
        self.tree.column("date", width=120, anchor="center")
        self.tree.column("type", width=110, anchor="center")
        self.tree.column("category", width=360, anchor="w")
        self.tree.column("amount", width=120, anchor="e")

        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=y_scroll.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        y_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        status = ttk.Label(main, textvariable=self.status_var, anchor="w", relief=tk.SUNKEN, padding=(8, 4))
        status.pack(fill=tk.X, pady=(8, 0))

    def add_manual_record(self) -> None:
        category = self.category_var.get().strip()
        amount_raw = self.amount_var.get().strip().replace(",", ".")
        record_type = self.type_var.get().strip()

        if not category:
            messagebox.showwarning("Проверка", "Введите категорию.")
            return

        amount = self._parse_amount(amount_raw)
        if amount is None:
            messagebox.showwarning("Проверка", "Сумма должна быть числом больше 0.")
            return

        date_str = datetime.now().strftime("%Y-%m-%d")
        new_record = Record(date_str, record_type, category, amount)

        added = self._add_record(new_record)
        if not added:
            messagebox.showinfo("Дубликат", "Такая запись уже существует.")
            return

        self.category_var.set("")
        self.amount_var.set("")
        self.status_var.set("Запись добавлена вручную.")

    def import_xlsx(self) -> None:
        if openpyxl is None:
            messagebox.showerror("Ошибка", "Для импорта нужен пакет openpyxl: pip install openpyxl")
            return

        path = filedialog.askopenfilename(
            title="Выберите Excel файл",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not path:
            return

        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb.active
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл:\n{exc}")
            return

        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            messagebox.showwarning("Импорт", "Файл пустой.")
            return

        headers = [str(h).strip().lower() if h is not None else "" for h in rows[0]]
        idx_map = {name: i for i, name in enumerate(headers)}
        required = ("тип", "категория", "сумма")
        missing = [c for c in required if c not in idx_map]
        if missing:
            messagebox.showerror(
                "Ошибка формата",
                "Не найдены обязательные колонки: " + ", ".join(missing) + "\n"
                "Нужны: Тип, Категория, Сумма. Опционально: Дата.",
            )
            return

        date_idx = idx_map.get("дата")
        type_idx = idx_map["тип"]
        category_idx = idx_map["категория"]
        amount_idx = idx_map["сумма"]

        ok_count = 0
        duplicate_count = 0
        error_count = 0

        for row in rows[1:]:
            try:
                raw_type = self._normalize_type(row[type_idx] if type_idx < len(row) else None)
                raw_category = str(row[category_idx]).strip() if category_idx < len(row) and row[category_idx] is not None else ""
                amount_cell = row[amount_idx] if amount_idx < len(row) else None
                amount = self._parse_amount("" if amount_cell is None else str(amount_cell))

                if not raw_type or not raw_category or amount is None:
                    error_count += 1
                    continue

                if date_idx is not None and date_idx < len(row):
                    date_str = self._normalize_date(row[date_idx])
                else:
                    date_str = datetime.now().strftime("%Y-%m-%d")

                rec = Record(date_str, raw_type, raw_category, amount)
                if self._add_record(rec):
                    ok_count += 1
                else:
                    duplicate_count += 1
            except Exception:
                error_count += 1

        self.status_var.set(
            f"Импорт завершен: добавлено {ok_count}, дубликатов {duplicate_count}, ошибок {error_count}."
        )
        messagebox.showinfo(
            "Импорт завершен",
            f"Добавлено: {ok_count}\nДубликатов: {duplicate_count}\nОшибок: {error_count}",
        )

    def _add_record(self, rec: Record) -> bool:
        key = (rec.date_str, rec.record_type, rec.category.lower(), rec.amount)
        if key in self.record_keys:
            return False
        self.record_keys.add(key)
        self.records.append(rec)
        self.tree.insert("", tk.END, values=(rec.date_str, rec.record_type, rec.category, f"{rec.amount:.2f}"))
        return True

    @staticmethod
    def _parse_amount(value: str) -> Decimal | None:
        try:
            amount = Decimal(value.strip())
            if amount <= 0:
                return None
            return amount.quantize(Decimal("0.01"))
        except (InvalidOperation, AttributeError):
            return None

    @staticmethod
    def _normalize_type(raw_value: object) -> str:
        value = "" if raw_value is None else str(raw_value).strip().lower()
        if value in {"доход", "income", "inc", "+"}:
            return "Доход"
        if value in {"расход", "expense", "exp", "-"}:
            return "Расход"
        return ""

    @staticmethod
    def _normalize_date(raw_value: object) -> str:
        if raw_value is None or str(raw_value).strip() == "":
            return datetime.now().strftime("%Y-%m-%d")

        if isinstance(raw_value, datetime):
            return raw_value.strftime("%Y-%m-%d")

        text = str(raw_value).strip()
        formats = ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y")
        for fmt in formats:
            try:
                return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
            except ValueError:
                continue
        return datetime.now().strftime("%Y-%m-%d")


def main() -> None:
    root = tk.Tk()
    app = FinanceDiaryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
