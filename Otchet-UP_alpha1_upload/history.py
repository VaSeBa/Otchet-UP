# -*- coding: utf-8 -*-
"""История показателей по месяцам (История.xlsx) — источник данных для всех графиков.

Листы:  ОП (Год, Месяц_№, Группа, СЧ, СЯЧ, ШЧ, ШЕ, Замечание)
        КАТ (Год, Месяц_№, Категория, СЧ, СЯЧ, ШЧ)
        Текучесть (Год, Месяц_№, Общий, чел., Общий, %, Чистый, чел., Чистый, %, Замечание)
        ДЕФ, Причины — снимки по месяцам (для справки и повторной сборки)
Повторный прогон месяца заменяет его строки, а не дублирует.
Файл можно править руками (например, исправить ошибочный август) — графики возьмут правку.
"""
from pathlib import Path

import pandas as pd

SHEETS = ["ОП", "КАТ", "Текучесть", "ДЕФ", "Причины"]


def load(path):
    path = Path(path)
    if not path.exists():
        return {s: pd.DataFrame() for s in SHEETS}
    x = pd.read_excel(path, sheet_name=None)
    return {s: x.get(s, pd.DataFrame()) for s in SHEETS}


def _upsert(old, new, year, month):
    if not old.empty:
        old = old[~((old["Год"] == year) & (old["Месяц_№"] == month))]
    new = new.assign(**{"Год": year, "Месяц_№": month})
    cols = ["Год", "Месяц_№"] + [c for c in new.columns if c not in ("Год", "Месяц_№")]
    out = pd.concat([old, new[cols]], ignore_index=True) if not old.empty else new[cols]
    return out.sort_values(["Год", "Месяц_№"], kind="stable").reset_index(drop=True)


def update(path, res, prior=None, save=True):
    """Дописывает (или перезаписывает) отчётный месяц в историю."""
    h = load(path) if prior is None else prior
    y, m = res["year"], res["month"]
    op = res["op"][["Группа", "СЧ", "СЯЧ", "ШЧ", "ШЕ"]]
    op = op[(op["СЧ"] > 0) | op["ШЧ"].fillna(0).gt(0)]          # закрытые ОП не дописываем
    h["ОП"] = _upsert(h["ОП"], op.assign(Замечание=""), y, m)
    h["КАТ"] = _upsert(h["КАТ"], res["cat"][["Категория", "СЧ", "СЯЧ", "ШЧ"]], y, m)
    t = res["tek"]
    if t is not None:                    # нет файла «Причины» — текучесть месяца не трогаем
        h["Текучесть"] = _upsert(h["Текучесть"], pd.DataFrame([{
            "Общий, чел.": t["Общий, чел."], "Общий, %": round(t["Общий, %"], 4),
            "Чистый, чел.": t["Чистый, чел."], "Чистый, %": round(t["Чистый, %"], 4),
            "ССЧ": t["ССЧ"], "Замечание": ""}]), y, m)
    h["ДЕФ"] = _upsert(h["ДЕФ"], res["def"], y, m)
    if res["top"] is not None:
        h["Причины"] = _upsert(h["Причины"], res["top"], y, m)
    if save:
        write(path, h)
    return h


def write(path, h):
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for s in SHEETS:
            if not h[s].empty:
                h[s].to_excel(xw, sheet_name=s, index=False)


def year_slice(h, year, upto_month):
    """Строки истории за год до отчётного месяца включительно."""
    out = {}
    for s, df in h.items():
        if df.empty:
            out[s] = df
            continue
        out[s] = df[(df["Год"] == year) & (df["Месяц_№"] <= upto_month)]
    return out
