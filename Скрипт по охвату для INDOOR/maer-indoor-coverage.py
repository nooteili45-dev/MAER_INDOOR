import pandas as pd
import numpy as np
import openpyxl
from typing import Optional

# ============ УТИЛИТЫ ============

TARGET_COLS = [
    'Клиент','Регион','Город','Бренд ресторана','Адрес',
    'Количество экранов','Количество Экранов (залы и веранды) май-окт.',
    'Период работы в сутки в часах','Локальный коэффициент',
    'OTS (за период размещения)','Визиты (за период размещения)',
    'Средняя проходимость месяц'
]

# ключевые заголовки, по которым ищем строку шапки
KEY_HEADERS = {'Адрес','Город','Регион','Локальный коэффициент'}

def _clean_cols(cols: pd.Index) -> pd.Index:
    return (cols.astype(str)
            .str.replace('\xa0', ' ', regex=False)
            .str.replace('\u202f', ' ', regex=False)
            .str.replace('\u2009', ' ', regex=False)
            .str.replace(r'\s+', ' ', regex=True)
            .str.strip())

def _find_header_row(df_nohdr: pd.DataFrame) -> int:
    for i, row in df_nohdr.iterrows():
        values = set(str(x).strip() for x in row.values if pd.notna(x))
        if values & KEY_HEADERS:
            return i
    return -1

def _read_visible_rows(filepath: str, sheet_name: str) -> pd.DataFrame:
    wb = openpyxl.load_workbook(filepath, data_only=True)
    if sheet_name not in wb.sheetnames:
        return pd.DataFrame()
    ws = wb[sheet_name]

    visible = []
    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if ws.row_dimensions[r_idx].hidden:
            continue
        visible.append(row)
    if not visible:
        return pd.DataFrame()

    return pd.DataFrame(visible)

def _load_table(filepath: str, sheet_name: str) -> pd.DataFrame:
    # 1) только видимые строки
    raw = _read_visible_rows(filepath, sheet_name)
    if not raw.empty:
        header_row = _find_header_row(raw)
        if header_row != -1:
            headers = _clean_cols(pd.Index(raw.iloc[header_row].astype(str)))
            body = raw.iloc[header_row+1:].reset_index(drop=True)
            body.columns = headers
            return body

    # 2) фолбэк: читаем полностью и ищем шапку
    try:
        nohdr = pd.read_excel(filepath, sheet_name=sheet_name, header=None)
    except Exception:
        return pd.DataFrame()

    hdr_row = _find_header_row(nohdr)
    if hdr_row == -1:
        return pd.DataFrame()

    df = pd.read_excel(filepath, sheet_name=sheet_name, header=hdr_row)
    df.columns = _clean_cols(df.columns)
    return df.reset_index(drop=True)

def _finalize(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = _clean_cols(df.columns)

    # склейка дубликатов колонок
    dup_names = df.columns[df.columns.duplicated()].unique()
    if len(dup_names) > 0:
        for name in dup_names:
            same = [c for c in df.columns if c == name]
            merged = df[same].bfill(axis=1).iloc[:, 0]
            df[name] = merged
            df.drop(columns=same[1:], inplace=True)

    df = df.loc[:, ~df.columns.duplicated(keep='first')]

    out = df.reindex(columns=TARGET_COLS)

    numeric_like = [
        'Количество экранов',
        'Количество Экранов (залы и веранды) май-окт.',
        'Период работы в сутки в часах',
        'Локальный коэффициент',
        'OTS (за период размещения)',
        'Визиты (за период размещения)',
        'Средняя проходимость месяц',
    ]
    for c in numeric_like:
        if c in out.columns:
            out[c] = pd.to_numeric(out[c], errors='coerce')

    return out

# ============ ЧТЕНИЕ КНИГИ ============

def read_file(filepath) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    df_sdek  = _load_table(filepath, 'СДЭК ')
    df_vasil = _load_table(filepath, 'Васильчуки')
    df_bk    = _load_table(filepath, 'Бургер Кинг')
    df_choko = _load_table(filepath, 'Шоколадница')
    return df_sdek, df_vasil, df_bk, df_choko

# ============ ПРОЦЕССИНГ ЛИСТОВ ============

def process_SDEK(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=TARGET_COLS)
    df = df.copy()
    df.columns = _clean_cols(df.columns)
    df.insert(0, 'Клиент', 'СДЭК')
    df = df.rename(columns={'Визиты  (за период размещения)':'Визиты (за период размещения)'})
    df = df.drop(columns=['Округ','GID','Стоимость размещения за период, без НДС ',
                          'Широта','Долгота','Тех.Требования','Размер экрана','Фото'],
                 errors='ignore')
    return _finalize(df)

def process_VASIL(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=TARGET_COLS)
    df = df.copy()
    df.columns = _clean_cols(df.columns)
    df.insert(0, 'Клиент', 'Васильчуки')
    df = df.rename(columns={
        '\nКоличество Экранов (залы)\nноя-апр.':'Количество экранов',
        '\nКоличество Экранов (залы и веранды)\nмай-окт.':'Количество Экранов (залы и веранды) май-окт.'
    })
    df = df.drop(columns=['GID','Стоимость размещения за период, без НДС ','Широта','Долгота','Фото',
                          'Общая площадь кафе или ресторана, кв.м',
                          'Общая площадь ТВ-экранов\n(залы и веранды), кв.м',
                          'Среднее время пребывания в локации в мин','OTS в месяц',
                          'Тех.Требования','Размер экрана'],
                 errors='ignore')
    return _finalize(df)

def process_BK(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=TARGET_COLS)
    df = df.copy()
    df.columns = _clean_cols(df.columns)
    df.insert(0, 'Клиент', 'Бургер Кинг')
    df = df.rename(columns={'Регион РФ':'Регион','Населенный пункт':'Город','Название,  адрес локации':'Адрес'})
    df = df.drop(columns=['Округ','GID','Стоимость размещения за период, без НДС ',
                          'Широта','Долгота','BKE Формат','Тех параметры панелей ( если отличаются) ',
                          'Тех.Требования','Размер экрана','Фото'],
                 errors='ignore')
    if 'Адрес' in df.columns and not df.empty and pd.isna(df['Адрес'].iloc[-1]):
        df = df.iloc[:-1]
    return _finalize(df)

def process_CHOKO(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=TARGET_COLS)
    df = df.copy()
    df.columns = _clean_cols(df.columns)
    df.insert(0, 'Клиент', 'Шоколадница')
    df = df.rename(columns={'Регион РФ':'Регион','Населенный пункт':'Город',
                            'Кол-во визитов(за период размещения)':'Визиты (за период размещения)'})
    df = df.drop(columns=['Округ','GID','Количество визитов по чекам  за месяц',
                          'Тех.Требования','Размер экрана','Широта','Долгота','Фото'],
                 errors='ignore')
    return _finalize(df)

# ============ ОБЪЕДИНЕНИЕ / СВОДНАЯ / КОЭФФЫ ============

def concate_DF(dfs: list[pd.DataFrame], filename: str, save: bool = False) -> pd.DataFrame:
    dfs = [d for d in dfs if d is not None and not d.empty]
    if not dfs:
        return pd.DataFrame(columns=TARGET_COLS)
    combined_df = pd.concat(dfs, ignore_index=True)
    if save:
        if not filename.lower().endswith((".xlsx", ".xls")):
            filename += ".xlsx"
        combined_df.to_excel(filename, index=False)
        print(f"Файл сохранён: {filename}")
    return combined_df

def pivot_df(combined_df: pd.DataFrame) -> pd.DataFrame:
    if combined_df is None or combined_df.empty:
        return pd.DataFrame()
    df1 = combined_df.copy()
    pivot = pd.pivot_table(
        df1,
        index='Город',
        columns='Клиент',
        values='Визиты (за период размещения)',
        aggfunc=['count','sum'],
        fill_value=0
    ).fillna(0).infer_objects(copy=False)
    pivot.columns = [f"{c1}_{c0}" for c0, c1 in pivot.columns]  # "<Клиент>_<agg>"
    pivot['Итог Кол-во гор'] = pivot.filter(like='_count').sum(axis=1)
    return pivot

def add_coefs(pivot: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Добавляет по-строчные вычисления, размещает новые колонки сразу
    после 'Итог Кол-во гор' и возвращает (pivot_with_rows, totals_df).
    """
    if pivot is None or pivot.empty:
        empty_totals = pd.DataFrame({'Сумма без коэф':[0.0], 'Сумма c коэф':[0.0]})
        return pivot, empty_totals

    clients = ['Бургер Кинг', 'Васильчуки', 'СДЭК', 'Шоколадница']

    # гарантируем наличие *_count/_sum
    for c in clients:
        for suf in ('count', 'sum'):
            col = f'{c}_{suf}'
            if col not in pivot.columns:
                pivot[col] = 0

    # база без коэф по строке
    def row_base_sum(row):
        total = 0.0
        for c in clients:
            if row[f'{c}_count'] > 0:
                total += row[f'{c}_sum']
        return total

    pivot['Визиты (за период размещения)'] = pivot.apply(row_base_sum, axis=1)

    # коэффициент по строке
    def row_coef(row):
        sdek  = row['СДЭК_count'] > 0
        bk    = row['Бургер Кинг_count'] > 0
        vasil = row['Васильчуки_count'] > 0
        choko = row['Шоколадница_count'] > 0

        if sdek and bk and vasil: return 0.9
        if sdek and bk and choko: return 0.9
        if bk and vasil and choko: return 0.8
        if sdek and bk:           return 0.8
        if sdek and vasil:        return 0.88
        if sdek and choko:        return 0.88
        if bk and vasil:          return 0.6
        if bk and choko:          return 0.65
        if vasil and choko:       return 0.55
        return 1.0

    pivot['Коэф'] = pivot.apply(row_coef, axis=1)
    pivot['Визиты (за период размещения)_с_коэф'] = (
        pivot['Визиты (за период размещения)'] * pivot['Коэф']
    )

    # понятные названия, как на скрине
    add_after = 'Итог Кол-во гор'
    new_cols = ['Сумма без коэф (по городу)', 'Сумма с коэф (по городу)']
    pivot[new_cols[0]] = pivot['Визиты (за период размещения)']
    pivot[new_cols[1]] = pivot['Визиты (за период размещения)_с_коэф']

    # Переставим новые колонки сразу после 'Итог Кол-во гор'
    if add_after in pivot.columns:
        cols = list(pivot.columns)
        # уберём, если уже есть (чтобы не дублировать при повторных вызовах)
        for nc in new_cols:
            if nc in cols:
                cols.remove(nc)
        insert_at = cols.index(add_after) + 1
        cols[insert_at:insert_at] = new_cols
        pivot = pivot.reindex(columns=cols)

    totals = pd.DataFrame({
        'Сумма без коэф': [pivot['Визиты (за период размещения)'].sum().round()],
        'Сумма c коэф'  : [pivot['Визиты (за период размещения)_с_коэф'].sum().round()]
    })

    return pivot, totals

# ============ MAIN ============

if __name__ == '__main__':
    filepath = '/Users/alexander/Downloads/MAER_INDOOR (15.09)_ДЛЯ ТЕСТА.xlsx'

    df_sdek, df_vasil, df_bk, df_choko = read_file(filepath)

    new_df_sdek  = process_SDEK(df_sdek)
    new_df_vasil = process_VASIL(df_vasil)
    new_df_bk    = process_BK(df_bk)
    new_df_choko = process_CHOKO(df_choko)

    combined_df = concate_DF(
        [new_df_sdek, new_df_vasil, new_df_bk, new_df_choko],
        filename='Скрипт по охвату для INDOOR/TEST12',
        save=True
    )

    pivot = pivot_df(combined_df)
    pivot, totals = add_coefs(pivot)  # теперь и расчёт, и перестановка колонок — тут

    # сохраняем уже обновлённую сводную
    pivot_out_path = 'Скрипт по охвату для INDOOR/tt2.xlsx'
    pivot.to_excel(pivot_out_path)
    print(f"Сводная сохранена: {pivot_out_path}")
    print(totals)
