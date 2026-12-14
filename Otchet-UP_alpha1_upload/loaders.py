# -*- coding: utf-8 -*-
"""Чтение сырых выгрузок 1С и приведение их к «плоским» таблицам."""
import re
from pathlib import Path

import pandas as pd

import config as C

try:                                     # в 5–10 раз быстрее openpyxl
    import python_calamine  # noqa: F401
    ENGINE = "calamine"
except ImportError:
    ENGINE = "openpyxl"


def _norm_name(s: str) -> str:
    return re.sub(r"[!_\s]+", " ", s.lower()).strip()


def find_file(folder: Path, key: str) -> Path:
    """Ищет файл источника по части имени (регистр, «!», «_» не важны)."""
    pat = C.SOURCES[key]["pattern"]
    if key == "prichiny":
        hits = [p for p in folder.glob("*.xls*") if p.stem.casefold().strip() in ("п", "p")]
        if not hits:
            raise FileNotFoundError("Не найдена сырая выгрузка увольнений п.xlsx")
        return max(hits, key=lambda p: p.stat().st_mtime)
    def ok(name: str) -> bool:
        # короткие маски («нн», «сяч») ищем как отдельное слово, длинные — как подстроку
        return pat in name.split() if len(pat) <= 3 else pat in name
    hits = [p for p in folder.glob("*.xls*")
            if not p.name.startswith("~$") and ok(_norm_name(p.stem))]
    if not hits:
        raise FileNotFoundError(f"Не найден файл для «{key}» (маска «{pat}») в {folder}")
    return max(hits, key=lambda p: p.stat().st_mtime)   # самый свежий


def clean_text(s: pd.Series) -> pd.Series:
    """Неразрывные пробелы → обычные, двойные пробелы → один, обрезка краёв."""
    return (s.astype("string")
             .str.replace("\xa0", " ", regex=False)
             .str.replace(r"\s+", " ", regex=True)
             .str.strip()
             .replace("", pd.NA))


def clean_fio(s: pd.Series) -> pd.Series:
    """Убирает ведущее «- » (так 1С выводит ФИО без фамилии) и лишние пробелы."""
    return clean_text(s).str.replace(r"^-\s*", "", regex=True)


def parse_dates(s: pd.Series) -> pd.Series:
    """Даты бывают «13.05.2025», «10.11.2025 0:00:00» и «2026-09-07 00:00:00»."""
    s = s.str.slice(0, 10)
    iso = s.str.match(r"^\d{4}-\d{2}-\d{2}$", na=False)
    out = pd.to_datetime(s.where(~iso), format="%d.%m.%Y", errors="coerce")
    out[iso] = pd.to_datetime(s[iso], format="%Y-%m-%d", errors="coerce")
    return out


def read_raw(path: Path, key: str) -> pd.DataFrame:
    """Читает лист, находит строку шапки по маркеру, отрезает служебную часть 1С."""
    src = C.SOURCES[key]
    raw = pd.read_excel(path, sheet_name=src["sheet"] or 0, header=None,
                        dtype=str, engine=ENGINE)
    marker = src["marker"]
    hdr = None
    for i in range(min(len(raw), 60)):
        if (raw.iloc[i].astype(str).str.strip() == marker).any():
            hdr = i
            break
    if hdr is None:
        raise ValueError(f"{path.name}: не найдена шапка (ячейка «{marker}»)")

    # «шапка» отчёта 1С над таблицей (Организация, Количество, Отбор…) — для сверки
    meta = {}
    for i in range(hdr):
        vals = [str(v).strip() for v in raw.iloc[i] if pd.notna(v) and str(v).strip()]
        if len(vals) >= 2:
            meta[vals[0]] = vals[1]

    df = raw.iloc[hdr + 1:].copy()
    df.columns = [str(c).strip() if pd.notna(c) else f"_empty_{j}"
                  for j, c in enumerate(raw.iloc[hdr])]
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
    df = df[[c for c in df.columns if not c.startswith("_empty_")]]
    # строки «Итого» в конце выгрузки
    first = df.columns[0]
    df = df[~df[first].astype(str).str.strip().str.lower().str.startswith("итого")]
    df = df.rename(columns=C.RENAME.get(key, {}))

    for col in df.columns:
        df[col] = clean_fio(df[col]) if col == "fio" else clean_text(df[col])
    for col in C.DATE_COLS:
        if col in df.columns:
            df[col] = parse_dates(df[col])
    for col in C.NUM_COLS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col].str.replace(",", "."), errors="coerce")
    df.attrs["source"] = path.name
    df.attrs["header_row"] = hdr + 1
    df.attrs["meta"] = meta
    return df.reset_index(drop=True)


def op_group(op: pd.Series) -> pd.Series:
    """Название ОП из выгрузки → группа для слайдов (без учёта регистра)."""
    return (op.str.upper().str.replace(r"[–—−]", "-", regex=True).str.replace("«", '"').str.replace("»", '"').str.strip().map(C.OP_GROUP))


# ---------------------------------------------------------------------------
# Увольнения: два формата
#   а) подготовленный файл «Причины» (лист Sheet1 + лист-справочник «Причины»);
#   б) сырая выгрузка 1С «Причины увольнения за период» — шапка в две строки,
#      статуса «входит/не входит» нет, он берётся из справочника.
# ---------------------------------------------------------------------------
RAW_PR_RENAME = {
    "Сотрудник.Таб. номер": "tab",
    "Сотрудник": "fio",
    "Причина по мнению HR": "prichina",
    "Увольнение.Дата увольнения": "d_uvol",
    "Прием на работу.Дата приема": "d_priem",
    "Увольнение.Статья ТК РФ": "statya",
    "Подразделение.Функциональный блок (Подразделения)": "blok_zgd",
    "Подразделение.Подразделение верхнего уровня (для отчетов) (Подразделения)": "op",
}


def norm_reason(s: pd.Series) -> pd.Series:
    """Причины в 1С бывают в разном регистре и с лишними пробелами — к ВЕРХНЕМУ регистру."""
    return clean_text(s).str.upper()


def read_prichiny(path: Path) -> pd.DataFrame:
    sheets = pd.ExcelFile(path, engine=ENGINE).sheet_names
    if C.SOURCES["prichiny"]["sheet"] in sheets:
        df = read_raw(path, "prichiny")
        df["prichina"] = norm_reason(df["prichina"])
        if "status_tek" not in df.columns:
            df["status_tek"] = pd.Series(pd.NA, index=df.index, dtype="string")
        df.attrs["format"] = "подготовленный файл"
        return df
    raw = pd.read_excel(path, sheet_name=0, header=None, dtype=str, engine=ENGINE)
    hdr = next((i for i in range(min(len(raw), 40))
                if (raw.iloc[i].astype(str).str.strip() == "Причина по мнению HR").any()), None)
    if hdr is None:
        raise ValueError(f"{path.name}: не найдена шапка (ячейка «Причина по мнению HR»)")
    top, sub = raw.iloc[hdr], raw.iloc[hdr + 1]
    # вторая строка шапки уточняет первую (объединённые ячейки «сотрудник», «группа»)
    sub_is_header = sub.notna().sum() and not sub.astype(str).str.match(r"^\d{2}\.\d{2}\.\d{4}").any()
    names = []
    for j in range(raw.shape[1]):
        v = sub.iloc[j] if sub_is_header and pd.notna(sub.iloc[j]) else top.iloc[j]
        names.append(str(v).strip() if pd.notna(v) else f"_empty_{j}")
    df = raw.iloc[hdr + (2 if sub_is_header else 1):].copy()
    df.columns = names
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
    df = df[[c for c in df.columns if not c.startswith("_empty_")]].rename(columns=RAW_PR_RENAME)
    df = df[df["tab"].notna()]
    for col in df.columns:
        df[col] = clean_fio(df[col]) if col == "fio" else clean_text(df[col])
    for col in ("d_uvol", "d_priem"):
        if col in df.columns:
            df[col] = parse_dates(df[col])
    df["prichina"] = norm_reason(df["prichina"])
    df["status_tek"] = pd.NA                      # проставится по справочнику
    df.attrs.update(source=path.name, header_row=hdr + 1, meta={}, format="выгрузка 1С")
    return df.reset_index(drop=True)


def read_sprav(pr_path: Path, folder: Path, base: Path) -> pd.DataFrame:
    """Справочник причин: лист «Причины» в файле увольнений, иначе файл
    «Справочник причин*.xlsx» в папке выгрузок, иначе рядом с программой."""
    sheet = C.SOURCES["prichiny_sprav"]["sheet"]
    candidates = [pr_path] if pr_path else []
    for d in (folder, base):
        candidates += sorted(d.glob("*.xls*"), key=lambda p: -p.stat().st_mtime)
    for p in candidates:
        if p.name.startswith("~$"):
            continue
        if p != pr_path and "справочник причин" not in _norm_name(p.stem):
            continue
        try:
            if sheet in pd.ExcelFile(p, engine=ENGINE).sheet_names:
                sp = read_raw(p, "prichiny_sprav")
                sp["prichina"] = norm_reason(sp["prichina"])
                return sp.dropna(subset=["prichina"])
        except Exception:
            continue
    raise FileNotFoundError("Не найден справочник причин (лист «Причины» с колонками "
                            "«Наименование» и «ГСП_Исключить»)")
