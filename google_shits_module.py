import pandas as pd
from datetime import datetime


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
        usecols=[0,1,2],
        names=['garage','amount','due_date'],
        dtype={'garage':str}
    )
    df['amount'] = pd.to_numeric(df['amount'], errors='coerce')
    df['due_date'] = pd.to_datetime(df['due_date'], errors='coerce')
    return df.dropna(subset=['amount','due_date']).reset_index(drop=True)

def match_payments_simple(arenda_df: pd.DataFrame, bank_path: str) -> pd.DataFrame:
    """
    Для каждого garage из arenda_df:
      - сканирует все ячейки листа выписки
      - при точном совпадении суммы ищет в той же строке первую ячейку,
        которую pandas может разобрать как дату
      - возвращает DataFrame с колонками:
        ['garage','due_date','amount','payment_date','status']
    """
    # Считаем весь лист без заголовков
    raw = pd.read_excel(bank_path, header=None, dtype=str)
    results = []

    for _, ar in arenda_df.iterrows():
        garage = ar['garage']
        due_date = ar['due_date']
        target_amt = round(float(ar['amount']), 2)
        payment_dt = pd.NaT

        # Пробегаем по строкам выписки
        for _, bank_row in raw.iterrows():
            # сначала ищем ячейку с нужной суммой
            found = False
            for cell in bank_row:
                if isinstance(cell, str):
                    s = (cell.replace(' ', '')
                             .replace('\u00A0', '')
                             .replace(',', '.')
                             .strip())
                    try:
                        if round(float(s), 2) == target_amt:
                            found = True
                            break
                    except ValueError:
                        continue
            if not found:
                continue

            # если нашли сумму, ищем в той же строке дату
            for cell in bank_row:
                # pandas умеет парсить и строки и числа в даты
                dt = pd.to_datetime(cell, dayfirst=True, errors='coerce')
                if pd.notna(dt):
                    payment_dt = dt
                    break

            break  # не ищем дальше по строкам

        status = 'Получен' if pd.notna(payment_dt) else 'Не найден'
        results.append({
            'garage':       garage,
            'due_date':     due_date,
            'amount':       target_amt,
            'payment_date': payment_dt,
            'status':       status
        })

    return pd.DataFrame(results)


if __name__ == '__main__':
    ar = load_arenda('test_data/arenda.xlsx')
    res = match_payments_simple(ar, 'test_data/print2.xlsx')
    print(res)
