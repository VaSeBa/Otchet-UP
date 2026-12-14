# -*- coding: utf-8 -*-
"""
Разовый перенос накопленной истории в «История.xlsx» (длинный формат).
Дальше история пополняется автоматически каждым месячным прогоном,
а графики строятся из неё — сводные таблицы и ручные диапазоны не нужны.

Запуск:
    python migrate_history.py --s13 "!Слайд 1-3.xlsx" --s48 "!Слайд 4-8.xlsx"
                              --pptx "Отчет блока по УП за СЕНТЯБРЬ 2026.pptx"
                              --year 2026 --out История.xlsx
"""
import argparse

import pandas as pd
from openpyxl import load_workbook

import config as C
from loaders import op_group

MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль",
          "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]
M = {m: i + 1 for i, m in enumerate(MONTHS)}


def month_no(x):
    return M.get(str(x).strip().lower())


def hist_op(path, year):
    """Лист «база»: блок «Месяц | ОП | СЧ | СЯЧ | ШЧ | ШЕ» начинается со строки,
    где во 2-м столбце стоит «Обособленное подразделение», а в 1-м — месяц."""
    raw = pd.read_excel(path, sheet_name="база", header=None, dtype=object)
    start = raw.index[(raw[0].map(month_no).notna())
                      & (raw[1].astype(str).str.strip() == "Обособленное подразделение")][0]
    df = raw.iloc[start:, :6].copy()
    df.columns = ["Месяц", "ОП", "СЧ", "СЯЧ", "ШЧ", "ШЕ"]
    df = df[df["ОП"].astype(str).str.strip() != "Обособленное подразделение"]
    df["Месяц_№"] = df["Месяц"].map(month_no)
    df = df.dropna(subset=["Месяц_№", "ОП"])
    grp = op_group(df["ОП"].astype(str).str.strip())
    df["Группа"] = grp.fillna(df["ОП"].astype(str).str.strip().replace({"АУП": "АУП"}))
    for c in ["СЧ", "СЯЧ", "ШЧ", "ШЕ"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["Год"] = year
    # признак подозрительных строк: СЯЧ == СЧ (так выглядят незаполненные месяцы)
    df["Замечание"] = ""
    df.loc[(df["СЯЧ"] == df["СЧ"]) & (df["СЧ"] > 50), "Замечание"] = "СЯЧ = СЧ — проверить"
    return df[["Год", "Месяц_№", "Группа", "СЧ", "СЯЧ", "ШЧ", "ШЕ", "Замечание"]]


def hist_cat(path, year):
    frames = []
    wb = load_workbook(path, data_only=True)       # берём вычисленные значения формул
    for sheet, metric in [("! СЧ КАТ", "СЧ"), ("! СЯЧ КАТ", "СЯЧ"), ("! ШР КАТ", "ШЧ")]:
        ws = wb[sheet]
        heads = [c.value for c in ws[1]][:13]
        for r in ws.iter_rows(min_row=2, max_row=14, max_col=13, values_only=True):
            cat = str(r[0]).strip()
            if cat == "в т.ч. АТУ ИТР" or cat.replace("  ", " ") == "в т.ч. АТУ ИТР":
                cat = "в т.ч. АТУ ИТР"
            for h, v in zip(heads[1:], r[1:]):
                if v is not None and month_no(h):
                    frames.append({"Год": year, "Месяц_№": month_no(h),
                                   "Категория": " ".join(cat.split()), "Показатель": metric,
                                   "Значение": v})
    df = pd.DataFrame(frames)
    df = (df.pivot_table(index=["Год", "Месяц_№", "Категория"], columns="Показатель",
                         values="Значение", aggfunc="first").reset_index())
    # «Итого» в пустых будущих месяцах — это нули от формул СУММ, убираем
    return df.dropna(subset=["СЧ", "СЯЧ"], how="all")


def hist_tek(pptx_path, year):
    """Таблица на слайде «Текучесть персонала» — единственное место, где есть и %, и чел."""
    from pptx import Presentation
    prs = Presentation(pptx_path)
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.has_table and "Коэффициент текучести" in sh.table.cell(0, 0).text:
                t = sh.table
                heads = [t.cell(0, j).text for j in range(len(t.columns))]
                rows = {t.cell(i, 0).text.strip(): [t.cell(i, j).text for j in range(len(t.columns))]
                        for i in range(1, len(t.rows))}
                out = []
                for j, h in enumerate(heads[1:], 1):
                    def num(key):
                        s = rows[key][j].replace("%", "").replace(",", ".").replace(" ", "")
                        v = float(s) if s else None
                        return v / 100 if (v is not None and "%" in key) else v
                    out.append({"Год": year, "Месяц_№": month_no(h),
                                "Общий, чел.": num("Общий, чел."), "Общий, %": num("Общий, %"),
                                "Чистый, чел.": num("Чистый, чел."), "Чистый, %": num("Чистый, %")})
                df = pd.DataFrame(out)
                bad = df["Чистый, чел."] > df["Общий, чел."]
                df["Замечание"] = bad.map({True: "Чистый > общего — проверить", False: ""})
                return df
    return pd.DataFrame()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--s13", required=True)
    ap.add_argument("--s48", required=True)
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--year", type=int, required=True)
    ap.add_argument("--out", default="История.xlsx")
    a = ap.parse_args()

    op = hist_op(a.s13, a.year)
    cat = hist_cat(a.s48, a.year)
    tek = hist_tek(a.pptx, a.year)
    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        op.to_excel(xw, sheet_name="ОП", index=False)
        cat.to_excel(xw, sheet_name="КАТ", index=False)
        tek.to_excel(xw, sheet_name="Текучесть", index=False)
    print(f"История сохранена: {a.out}")
    print(f"  ОП: {len(op)} строк, месяцы {sorted(op['Месяц_№'].unique())}; "
          f"с замечанием: {(op['Замечание'] != '').sum()}")
    print(f"  КАТ: {len(cat)} строк;  Текучесть: {len(tek)} мес.")


if __name__ == "__main__":
    main()
