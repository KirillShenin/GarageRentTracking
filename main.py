import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from datetime import datetime, timedelta
from calendar import monthrange
from openpyxl import load_workbook
import re
import os

date_pattern = re.compile(r"\b\d{2}[./]\d{2}[./]\d{4}\b")


def adjust_due_date(date: pd.Timestamp) -> pd.Timestamp:
    last_day = monthrange(date.year, date.month)[1]
    return date.replace(day=min(date.day, last_day))


def load_arenda(path: str) -> pd.DataFrame:
    """
    Загружает ARenda и возвращает DataFrame с колонками:
      - garage (str)
      - amount (float)
      - due_date (Timestamp)
    """
    df = pd.read_excel(
        path,
        header=0,
        usecols=[0, 1, 2],
        names=["garage", "amount", "due_date"],
        dtype={"garage": str},
    )
    df["amount"] = pd.to_numeric(df["amount"], errors="coerce")
    df["due_date"] = pd.to_datetime(df["due_date"], errors="coerce")
    return df.dropna(subset=["amount", "due_date"]).reset_index(drop=True)


def match_payments_simple(arenda_df: pd.DataFrame,
                          bank_path: str) -> pd.DataFrame:
    """
    Для каждого garage из arenda_df:
      - сканирует все ячейки листа выписки
      - при точном совпадении суммы ищет в той же строке первую ячейку,
        которую pandas может разобрать как дату
      - возвращает DataFrame с колонками:
        ['garage','due_date','amount','payment_date','status']
    """
    raw = pd.read_excel(bank_path, header=None, dtype=str)
    results = []

    for _, ar in arenda_df.iterrows():
        garage = ar["garage"]
        due_date = ar["due_date"]
        target_amt = round(float(ar["amount"]), 2)
        payment_dt = pd.NaT

        for _, bank_row in raw.iterrows():
            found = False
            for cell in bank_row:
                if isinstance(cell, str):
                    s = (
                        cell.replace(" ", "")
                        .replace("\u00A0", "")
                        .replace(",", ".")
                        .strip()
                    )
                    try:
                        if round(float(s), 2) == target_amt:
                            found = True
                            break
                    except ValueError:
                        continue
            if not found:
                continue
            for cell in bank_row:
                if isinstance(cell, str):
                    match = date_pattern.search(cell)
                    if match:
                        try:
                            dt = pd.to_datetime(
                                match.group(), dayfirst=True, format="%d.%m.%Y"
                            )
                            if pd.notna(dt):
                                payment_dt = dt
                                break
                        except Exception:
                            continue
                elif isinstance(cell, pd.Timestamp) and pd.notna(cell):
                    payment_dt = cell
                    break

            break

        today = pd.Timestamp.today().normalize()

        if pd.notna(payment_dt):
            # корректируем ожидание под длину месяца
            last_day = monthrange(payment_dt.year, payment_dt.month)[1]
            expected_day = min(due_date.day, last_day)
            expected_date = pd.Timestamp(
                payment_dt.year, payment_dt.month, expected_day
            )
            if payment_dt <= expected_date + timedelta(days=3):
                status = "Получен"
            else:
                status = "Просрочен"
        else:
            # если платежа нет — сравниваем с текущей датой
            last_day = monthrange(today.year, today.month)[1]
            expected_day = min(due_date.day, last_day)
            expected_date = pd.Timestamp(today.year, today.month, expected_day)
            if today <= expected_date + timedelta(days=3):
                status = "Срок не наступил"
            else:
                status = "Просрочен"

        results.append(
            {
                "garage": garage,
                "due_date": due_date,
                "amount": target_amt,
                "payment_date": payment_dt,
                "status": status,
            }
        )

    return pd.DataFrame(results)


def export_to_excel(df: pd.DataFrame):
    filename = f'result_{datetime.now().strftime("%Y-%m-%d")}.xlsx'
    df.to_excel(filename, index=False)

    wb = load_workbook(filename)
    ws = wb.active

    column_widths = {
        "A": 10,  # garage
        "B": 30,  # due_date
        "C": 10,  # amount
        "D": 30,  # payment_date
        "E": 30,  # status
    }

    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width

    wb.save(filename)
    return filename


class RentCheckerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Проверка оплат аренды")
        self.center_window(420, 280)
        self.root.configure(bg="#f7f7f7")

        self.arenda_file = None
        self.bank_file = None

        self.font_main = ("Segoe UI", 11)
        self.font_header = ("Segoe UI", 14, "bold")

        # Заголовок
        tk.Label(
            root, text="Проверка оплат аренды",
            font=self.font_header,
            bg="#f7f7f7"
        ).pack(pady=(20, 10))

        # Контейнер для кнопок
        btn_frame = tk.Frame(root, bg="#f7f7f7")
        btn_frame.pack(pady=5)

        # Кнопки
        self.btn_arenda = tk.Button(
            btn_frame,
            text="Выбрать файл аренды",
            font=self.font_main,
            width=30,
            command=self.select_arenda,
        )
        self.btn_arenda.pack(pady=5)

        self.btn_bank = tk.Button(
            btn_frame,
            text="Выбрать файл выписки",
            font=self.font_main,
            width=30,
            command=self.select_bank,
        )
        self.btn_bank.pack(pady=5)

        self.btn_run = tk.Button(
            btn_frame,
            text="Проверить оплаты",
            font=self.font_main,
            width=30,
            command=self.run_check,
        )
        self.btn_run.pack(pady=15)

        # Статус
        self.status_label = tk.Label(
            root, text="", font=("Segoe UI", 10), bg="#f7f7f7", fg="#333"
        )
        self.status_label.pack(pady=(0, 10))

    def select_arenda(self):
        self.arenda_file = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx")]
        )
        if self.arenda_file:
            messagebox.showinfo(
                "Файл аренды",
                f"Выбран файл: {os.path.basename(self.arenda_file)}"
            )

    def select_bank(self):
        self.bank_file = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx")]
        )
        if self.bank_file:
            messagebox.showinfo(
                "Файл выписки",
                f"Выбран файл: {os.path.basename(self.bank_file)}"
            )

    def run_check(self):
        if not self.arenda_file or not self.bank_file:
            messagebox.showerror("Ошибка", "Выберите оба файла.")
            return

        try:
            arenda = load_arenda(self.arenda_file)
            result = match_payments_simple(arenda, self.bank_file)
            output_file = export_to_excel(result)
            messagebox.showinfo("Готово",
                                f"Результат сохранён в файл:\n{output_file}"
                                )
        except Exception as e:
            messagebox.showerror("Ошибка",
                                 f"Что-то пошло не так:\n{e}"
                                 )

    def center_window(self, width=400, height=250):
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.root.geometry(f"{width}x{height}+{x}+{y}")


if __name__ == "__main__":
    root = tk.Tk()
    app = RentCheckerApp(root)
    root.mainloop()
