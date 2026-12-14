# -*- coding: utf-8 -*-
"""
Этап 2. Подготовка данных для презентации «Отчёт блока по УП».

Запуск:
    python prepare.py --in "папка_с_выгрузками" [--days 20] [--date 20.09.2026] [--out папка]

Результат: «Подготовка_<ММ.ГГГГ>.xlsx»
    Параметры      — что и откуда взято, N дней для СЯЧ, дата среза
    Проверки       — найденные ошибки/предупреждения по исходникам
    Свод_ОП        — СЧ и СЯЧ по группам ОП (слайды 1–4)
    Свод_КАТ       — СЧ и СЯЧ по категориям персонала (слайды 5–6)
    ДЕФ            — таблица дефицитных профессий (слайд 8)
    Текучесть      — общий/чистый, чел. (слайд 9)
    Причины_ТОП    — причины увольнений (слайд 10)
    СЧ, СЯЧ, НН, Увольнения — очищенные построчные данные
"""
import argparse
import calendar
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

import config as C
from reason_reference import load_reference
from loaders import ENGINE, find_file, op_group, read_prichiny, read_raw, read_sprav

BASE = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent

MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль",
          "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]


class Checks:
    """Накопитель замечаний: источник, проверка, кол-во, примеры, уровень."""

    def __init__(self):
        self.rows = []

    def add(self, source, text, n, examples=None, level="Предупреждение"):
        if n:
            ex = ""
            if examples is not None and len(examples):
                ex = "; ".join(map(str, list(examples)[:5]))
            self.rows.append({"Уровень": level, "Источник": source,
                              "Проверка": text, "Кол-во": int(n), "Примеры": ex})

    def frame(self):
        order = {"Ошибка": 0, "Предупреждение": 1, "Инфо": 2}
        df = pd.DataFrame(self.rows, columns=["Уровень", "Источник", "Проверка",
                                              "Кол-во", "Примеры"])
        return df.sort_values("Уровень", key=lambda s: s.map(order), kind="stable")


# ---------------------------------------------------------------------------
# Списочная численность
# ---------------------------------------------------------------------------
def build_sch(sch: pd.DataFrame, srez: pd.Timestamp, ck: Checks) -> pd.DataFrame:
    src = sch.attrs["source"]
    total_1c = sch.attrs["meta"].get("Количество", "").replace(" ", "").replace("\xa0", "")
    if total_1c.isdigit() and int(total_1c) != len(sch):
        ck.add(src, f"Итог в шапке 1С ({total_1c}) не равен числу строк ({len(sch)})",
               abs(int(total_1c) - len(sch)), level="Инфо")

    dup = sch[sch.tab.duplicated(keep=False)]
    ck.add(src, "Дубли табельных номеров", dup.tab.nunique(), dup.tab.unique(), "Ошибка")
    namesakes = sch[sch.fio.duplicated(keep=False)].sort_values("fio")
    ck.add(src, "Одинаковые ФИО с разными таб. номерами (тёзки или совместительство)",
           namesakes.fio.nunique(), namesakes.fio.unique(), "Инфо")

    sch = sch.copy()
    sch["op_group"] = op_group(sch.op)
    bad = sch[sch.op_group.isna()]
    ck.add(src, "ОП нет в справочнике OP_GROUP (config.py)", len(bad), bad.op.unique(), "Ошибка")

    sch["cat"] = sch.podkat.map(C.PODKAT_TO_CAT)
    bad = sch[sch.cat.isna()]
    ck.add(src, "Подкатегория нет в PODKAT_TO_CAT (config.py)", len(bad),
           bad.podkat.unique(), "Ошибка")

    osn = sch.cat.eq("Основные")
    dolzh = sch.dolzh.str.lower().fillna("")
    sch["sv_sk"] = osn & sch.svarka.isin(C.SVARKA_SK)
    sch["sv_tt"] = osn & sch.svarka.isin(C.SVARKA_TT)
    sch["montazh"] = osn & dolzh.str.contains(C.MONTAZH_REGEX, regex=True)
    sch["izol"] = osn & dolzh.str.contains(C.IZOL_REGEX, regex=True)
    sch["pto"] = sch.cat.eq("РСС") & sch.funk.eq(C.PTO_FUNK)
    sch["atu"] = sch.funk.eq(C.ATU_FUNK) & sch.podkat.isin(C.ATU_PODKAT)
    svar_no_type = osn & dolzh.str.contains("сварщик") & sch.svarka.isna()
    ck.add(src, "Сварщики без «Принадлежности к способу сварки» — не попадут в СК/ТТ",
           svar_no_type.sum(), sch.loc[svar_no_type, "tab"])

    if "d_uvol" in sch:
        dism = sch.d_uvol.notna() & (sch.d_uvol <= srez)
        ck.add(src, f"В списке «работающих» есть уволенные по дату среза {srez:%d.%m.%Y}"
                    + (" — исключены из СЧ" if C.SCH_EXCLUDE_DISMISSED else " — оставлены в СЧ"),
               dism.sum(), sch.loc[dism, "tab"], "Предупреждение")
        sch["v_sch"] = ~dism if C.SCH_EXCLUDE_DISMISSED else True
    else:
        sch["v_sch"] = True
    return sch


# ---------------------------------------------------------------------------
# Среднеявочная численность
# ---------------------------------------------------------------------------
def build_syach(sy: pd.DataFrame, sch: pd.DataFrame, n_days: int, ck: Checks):
    src = sy.attrs["source"]
    ck.add(src, "Строки без ОП (нет данных о подразделении)", sy.op.isna().sum(),
           sy.loc[sy.op.isna(), "tab"])

    # в файле СЯЧ = дни / дней в месяце; пересчитываем на фактически прошедшие N дней
    # сумма дней по сотруднику — для контроля N
    tot = sy.groupby("tab").dni.sum()
    over = tot[tot > n_days]
    ck.add(src, f"Дней явки больше N={n_days}: N задано меньше периода файла", len(over),
           over.index, "Ошибка")
    # строка = сотрудник × ОП: если человек за месяц работал на двух ОП,
    # его дни делятся между ними так же, как в файле
    sy = sy.assign(op_key=sy.op.fillna(""))
    per = (sy.groupby(["tab", "op_key"], as_index=False)
             .agg(dni=("dni", "sum"), op_syach=("op", "first"), org=("org", "first"),
                  fio=("fio", "first"), gdlr_gr=("gdlr_gr", "first"), strok=("dni", "size"))
             .drop(columns="op_key"))
    per["syach"] = per.dni / n_days

    ref = sch[["tab", "op_group", "cat", "sv_sk", "sv_tt", "montazh", "izol", "pto", "atu"]]
    per = per.merge(ref, on="tab", how="left", indicator=True)
    nomatch = per[per._merge == "left_only"].drop_duplicates("tab")
    own = nomatch[nomatch.org.isna() | nomatch.org.eq("ГСП-2")]
    other = nomatch.drop(own.index)
    verb = " — исключены из СЯЧ" if C.SYACH_SCOPE == "sch" else " — включены в СЯЧ"
    ck.add(src, "Нет в «Для СЧ»: сотрудники других организаций (аутстаффинг)" + verb,
           len(other), [f"{o}: {c}" for o, c in other.org.value_counts().items()], "Инфо")
    ck.add(src, "Нет в «Для СЧ»: ГСП-2 или организация не указана (уволены до среза?)" + verb,
           len(own), own.tab, "Предупреждение")
    by_file = op_group(per.op_syach.fillna(""))
    if C.SYACH_OP_SOURCE == "syach":           # место работы; если в СЯЧ пусто — кадровое ОП
        per["op_group"] = by_file.fillna(per.op_group)
    else:
        per["op_group"] = per.op_group.fillna(by_file)
    bad = per[per.op_syach.notna() & by_file.isna()]
    ck.add(src, "ОП из файла СЯЧ нет в справочнике OP_GROUP (config.py)", len(bad),
           bad.op_syach.unique(), "Ошибка")
    per["v_syach"] = per._merge.eq("both") if C.SYACH_SCOPE == "sch" else True
    return per.drop(columns="_merge")


# ---------------------------------------------------------------------------
# Своды
# ---------------------------------------------------------------------------
def svod_op(sch, per, ck, aup_ratio, aup_manual=None):
    a = sch[sch.v_sch].groupby("op_group").size().rename("СЧ")
    b = per[per.v_syach].groupby("op_group").syach.sum().rename("СЯЧ")
    df = pd.concat([a, b], axis=1).reindex(C.OP_ORDER).fillna(0)
    if aup_manual is not None:
        df.loc["АУП", "СЯЧ"] = aup_manual
        how = f"задано вручную: {aup_manual}"
    else:
        df.loc["АУП", "СЯЧ"] = round(df.loc["АУП", "СЧ"] * aup_ratio)
        how = f"СЧ {int(df.loc['АУП', 'СЧ'])} × {aup_ratio:.3f} = {int(df.loc['АУП', 'СЯЧ'])}"
    in_file = per[per.v_syach & per.op_group.eq("АУП")].syach.sum()
    ck.add("Своды", f"СЯЧ АУП оценена: {how} (по файлу СЯЧ у АУП {in_file:.1f} — "
                    f"заменено оценкой)", 1, level="Инфо")
    df["СЯЧ"] = df["СЯЧ"].round(0)
    return df.reset_index(names="Группа")


def with_totals(df, cols):
    """Добавляет строки «Все» и «Производственные» (= Все − PROD_EXCLUDE)."""
    df = df.set_index("Группа")
    df.loc["Все"] = df[cols].sum(min_count=1)
    df.loc["Производственные"] = df.loc["Все", cols] - df.loc[
        [g for g in C.PROD_EXCLUDE if g in df.index], cols].sum()
    return df.reset_index()


def svod_cat(sch, per):
    def count(frame, val):
        f = frame
        out = {c: (f.cat.eq(c) * val).sum() for c in C.CAT_TOP}
        out.update({"в т.ч. Сварщики СК": (f.sv_sk * val).sum(),
                    "в т.ч. Сварщики ТТ": (f.sv_tt * val).sum(),
                    "в т.ч. Монтажники": (f.montazh * val).sum(),
                    "в т.ч. Изолировщики": (f.izol * val).sum(),
                    "в т.ч. ПТО": (f.pto * val).sum(),
                    "в т.ч. АТУ ИТР": (f.atu * val).sum()})
        out["Итого"] = sum(out[c] for c in C.CAT_TOP)
        return pd.Series(out)
    s1 = sch[sch.v_sch]
    s2 = per[per.v_syach & per.cat.notna()].fillna({k: False for k in
                                                   ["sv_sk", "sv_tt", "montazh", "izol", "pto", "atu"]})
    df = pd.DataFrame({"СЧ": count(s1, 1), "СЯЧ": count(s2, s2.syach)}).reindex(C.CAT_ORDER)
    df["СЯЧ"] = df["СЯЧ"].astype(float).round(0)
    return df.reset_index(names="Категория")


def build_def(nn, ck):
    src = nn.attrs["source"]
    g = nn[nn.org.eq(C.DEF_ORG)].copy()
    ck.add(src, "Строки без организации/ОП", nn.org.isna().sum(), nn.loc[nn.org.isna(), "tab"])
    dolzh = g.dolzh.fillna("").str.split("/").str[0].str.lower()   # без «/подразделения/»
    rows = []
    for prof, rule in C.DEF_PROF.items():
        m = pd.Series(True, index=g.index)
        for field, cond in rule.items():
            if field == "dolzh_regex":
                m &= dolzh.str.contains(cond, regex=True)
            else:
                m &= g[field].isin(cond)
        f = g[m]
        absent = f[f.dni_otsut > C.DEF_ABSENT_DAYS]
        good = int(absent.kod.isin(C.DEF_GOOD_REASON_CODES).sum())
        rows.append({"Профессия": prof,
                     "Численность постоянно задействованных (человек)": len(f) - len(absent),
                     "Численность работников которые отсутствуют более двух месяцев": len(absent),
                     "из них, по уважительной причине": good,
                     "по не уважительной причине": len(absent) - good,
                     "Общая численность": len(f)})
    df = pd.DataFrame(rows)
    tot = df.drop(columns="Профессия").sum()
    df.loc[len(df)] = {"Профессия": "Итог", **tot.to_dict()}
    codes = g[g.dni_otsut > C.DEF_ABSENT_DAYS].kod.value_counts()
    unk = [c for c in codes.index if c not in C.DEF_GOOD_REASON_CODES | {"НН", "МН"}]
    ck.add(src, "Коды табеля среди отсутствующих >N дней, не отнесённые явно "
                "(считаются неуважительными)", codes[unk].sum() if unk else 0, unk)
    return df


def calc_ssch(sch, p_start, n_days):
    """Среднесписочная за дни 1..N: для каждого дня — сколько человек числилось
    (принят не позже дня, уволен не раньше дня), затем среднее."""
    days = pd.date_range(p_start, periods=n_days, freq="D")
    pr = sch.d_priem.fillna(pd.Timestamp.min)
    uv = sch.d_uvol.fillna(pd.Timestamp.max)
    counts = [int(((pr <= d) & (uv >= d)).sum()) for d in days]
    return sum(counts) / n_days


def read_shch(folder, ck, srez):
    """ШЧ за отчётный месяц. Порядок поиска:
    1) отдельный файл «ШЧ.xlsx» по шаблону программы (листы «ОП» и «КАТ»);
    2) файлы «!Слайд 1-3» (лист «база», строки месяца, столбец ШЧ) и
       «!Слайд 4-8» (лист «! ШР КАТ», столбец месяца) — как их заполняет отдел сейчас."""
    from loaders import _norm_name
    pat = C.SHCH_SOURCE["pattern"]
    files = [p for p in folder.glob("*.xls*") if not p.name.startswith("~$")]
    hits = [p for p in files if pat in _norm_name(p.stem).split()]
    if hits:
        path = max(hits, key=lambda p: p.stat().st_mtime)
        op = pd.read_excel(path, sheet_name=C.SHCH_SOURCE["sheet_op"])
        cat = pd.read_excel(path, sheet_name=C.SHCH_SOURCE["sheet_cat"])
        op["Группа"] = op["Группа"].astype(str).str.strip()
        cat["Категория"] = cat["Категория"].astype(str).str.split().str.join(" ")
        name = path.name
    else:
        s13 = [p for p in files if "слайд 1-3" in _norm_name(p.stem)]
        s48 = [p for p in files if "слайд 4-8" in _norm_name(p.stem)]
        if not s13 and not s48:
            ck.add("ШЧ", "Нет ни файла «ШЧ», ни «!Слайд 1-3»/«!Слайд 4-8» — ШЧ за месяц не заполнена",
                   1, level="Ошибка")
            return None, None, None
        mon = MONTHS[srez.month - 1]
        op = pd.DataFrame(columns=["Группа", "ШЧ"])
        cat = pd.DataFrame(columns=["Категория", "ШЧ"])
        names = []
        if s13:
            p13 = max(s13, key=lambda p: p.stat().st_mtime)
            b = pd.read_excel(p13, sheet_name="база", header=None, dtype=object)
            rows = b[b[0].astype(str).str.strip().str.lower() == mon]
            op = pd.DataFrame({"Группа": rows[1].astype(str).str.strip(),
                               "ШЧ": pd.to_numeric(rows[4], errors="coerce")})
            names.append(p13.name)
            if op.empty:
                ck.add(p13.name, f"На листе «база» нет строк за «{mon}» — ШЧ по ОП не заполнена",
                       1, level="Ошибка")
        if s48:
            p48 = max(s48, key=lambda p: p.stat().st_mtime)
            k = pd.read_excel(p48, sheet_name="! ШР КАТ", header=None, dtype=object)
            head = k.iloc[0].astype(str).str.strip().str.lower()
            col = head[head == mon].index
            if len(col):
                cat = pd.DataFrame({"Категория": k.iloc[1:, 0].astype(str).str.split().str.join(" "),
                                    "ШЧ": pd.to_numeric(k.iloc[1:, col[0]], errors="coerce")})
                cat = cat[cat["Категория"] != "Итого"]       # итог программа считает сама
            else:
                ck.add(p48.name, f"На листе «! ШР КАТ» нет столбца «{mon}»", 1, level="Ошибка")
            names.append(p48.name)
        name = " + ".join(names)
        ck.add("ШЧ", f"ШЧ взята из {name}", 1, level="Инфо")
    miss = op[op["ШЧ"].isna() & op["Группа"].isin(C.OP_ORDER[:-1])]
    ck.add(name, "Не заполнена ШЧ по группам ОП", len(miss), miss["Группа"])
    unk = set(op["Группа"]) - set(C.OP_ORDER)
    ck.add(name, "Неизвестные группы ОП в файле ШЧ", len(unk), unk, "Ошибка")
    if cat["ШЧ"].isna().all() if len(cat) else True:
        ck.add(name, "ШЧ по категориям за месяц не заполнена", 1, level="Ошибка")
    return Path(name), op[["Группа", "ШЧ"]], cat[["Категория", "ШЧ"]]


def build_tek(pr, sprav, ssch, ck, period_start, period_end):
    src = pr.attrs["source"]
    excl = pr.prichina.isin(C.TEK_EXCLUDE_REASONS)
    ck.add(src, "Исключены из текучести (не входят в СЧ): " + ", ".join(sorted(C.TEK_EXCLUDE_REASONS)),
           excl.sum(), pr.loc[excl, "tab"], "Инфо")
    pr = pr[~excl].copy()
    pr.attrs["source"] = src
    if pr.status_tek.isna().all():           # сырая выгрузка 1С: статус берём из справочника
        st = dict(zip(sprav.prichina, sprav.status_tek))
        pr["status_tek"] = pr.prichina.map(st)
        ck.add(src, "Статус «входит/не входит» проставлен по справочнику причин", 1, level="Инфо")
    ck.add(src, "Пустая причина по мнению HR (на слайде — «(пусто)»)",
           pr.prichina.isna().sum(), pr.loc[pr.prichina.isna(), "tab"], "Ошибка")
    ck.add(src, "Пустой «Статус» (входит/не входит в чистую текучесть)",
           pr.status_tek.isna().sum(), pr.loc[pr.status_tek.isna(), "tab"], "Ошибка")
    sp = sprav.dropna(subset=["prichina"]).copy()
    sp["key"] = sp.prichina
    unknown = set(pr.prichina.dropna()) - set(sp.key)
    ck.add(src, "Причины, которых нет в справочнике «Причины»", len(unknown), unknown, "Ошибка")
    m = pr.assign(key=pr.prichina).merge(sp[["key", "status_tek"]], on="key",
                                                     how="left", suffixes=("", "_sp"))
    diff = m[m.status_tek.notna() & m.status_tek_sp.notna() & (m.status_tek != m.status_tek_sp)]
    ck.add(src, "Статус в строке расходится со справочником", len(diff), diff.tab)
    out = pr[(pr.d_uvol < period_start) | (pr.d_uvol > period_end)]
    ck.add(src, "Дата увольнения вне отчётного месяца", len(out), out.tab)

    total, net = len(pr), int(pr.status_tek.eq(C.NET_STATUS).sum())
    tek = {"Общий, чел.": total, "Чистый, чел.": net, "ССЧ": round(ssch, 1),
           "Общий, %": total / ssch if ssch else None,
           "Чистый, %": net / ssch if ssch else None}
    top = (pr.prichina.fillna("(пусто)").value_counts().rename_axis("причина увольнения")
             .reset_index(name="количество"))
    top["%"] = top["количество"] / total
    top["Статус"] = top["причина увольнения"].map(dict(zip(sprav.prichina, sprav.status_tek))).fillna("Не определён")
    top = top.sort_values(["количество", "причина увольнения"], ascending=[False, True]).reset_index(drop=True)
    visible = top[top["причина увольнения"] != "(пусто)"].head(C.TOP_REASONS).copy()
    ck.add(src, "Не показано на слайде 10 (пустые и за пределами ТОП-32)", int(total - visible["количество"].sum()), level="Инфо")
    return tek, visible, top


# ---------------------------------------------------------------------------
def write_xlsx(path, sheets: dict):
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for j, col in enumerate(df.columns, 1):
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(200)])
                ws.column_dimensions[get_column_letter(j)].width = min(max(10, width + 2), 60)
                if str(col).endswith("%"):
                    for c in ws[get_column_letter(j)][1:]:
                        c.number_format = "0.00%"


def aup_ratio_from_history(hist_path):
    try:
        h = pd.read_excel(hist_path, sheet_name="ОП")
        a = h[(h["Группа"] == "АУП") & (h["СЧ"] > 0)]
        r = (a["СЯЧ"] / a["СЧ"]).mean()
        return float(r) if pd.notna(r) else C.AUP_SYACH_RATIO
    except Exception:
        return C.AUP_SYACH_RATIO


def run(folder, n_days, out_dir=None, date=None, aup_syach=None, ssch_manual=None,
        hist_path=None, log=print):
    """Весь расчёт месяца. Возвращает словарь с результатами для истории и презентации."""
    t0 = time.time()
    folder = Path(folder)
    out_dir = Path(out_dir) if out_dir else folder
    ck = Checks()
    if not n_days or int(n_days) < 1:
        raise ValueError("Не задано N — число дней для расчёта СЯЧ")
    n_days = int(n_days)

    files, data = {}, {}
    for key in C.SOURCES:
        try:
            files[key] = find_file(folder, key) if key != "prichiny_sprav" else None
        except FileNotFoundError:
            if key in C.OPTIONAL_SOURCES:
                data[key] = None
                log(f"  нет файла для «{key}» — эта часть отчёта не обновится")
                continue
            raise
        if key == "prichiny":
            data[key] = read_prichiny(files[key])
        elif key == "prichiny_sprav":
            try:
                data[key] = load_reference(folder)
            except FileNotFoundError as exc:
                raise FileNotFoundError(str(exc)) from exc
            files[key] = Path(data[key].attrs["source"])
        else:
            data[key] = read_raw(files[key], key)
        log(f"  прочитан {files[key].name}: {len(data[key])} строк ({time.time()-t0:.1f} c)")

    nn = data["nn"]
    srez = pd.to_datetime(date, dayfirst=True) if date else nn.d_otch.dropna().max()
    if pd.isna(srez):
        raise ValueError("Не удалось определить дату среза из файла НН — укажите её")
    dim = calendar.monthrange(srez.year, srez.month)[1]
    if n_days > dim:
        raise ValueError(f"N={n_days} больше числа дней в месяце ({dim})")
    p_start, p_end = srez.replace(day=1), srez.replace(day=dim)

    sy = data["syach"]
    if sy.dni.max() > n_days:
        ck.add(files["syach"].name, f"Максимум дней явки в файле ({int(sy.dni.max())}) "
                                    f"больше N={n_days} — проверьте N", 1, level="Ошибка")
    nn_date = nn.d_otch.dropna().max()
    if pd.notna(nn_date) and n_days != nn_date.day:
        ck.add("Параметры", f"N={n_days} не совпадает с числом отчётной даты НН "
                            f"({nn_date:%d.%m.%Y}) — убедитесь, что это верно", 1)

    sch = build_sch(data["sch"], srez, ck)
    per = build_syach(sy, sch, n_days, ck)
    ratio = aup_ratio_from_history(hist_path) if hist_path else C.AUP_SYACH_RATIO
    op = svod_op(sch, per, ck, ratio, aup_syach)
    # АУП в файле СЯЧ нет: его оценку раскладываем поровну на сотрудников АУП,
    # чтобы СЯЧ по категориям (слайд 6) сходилась со СЯЧ по ОП (слайд 1)
    aup = sch[sch.v_sch & sch.op_group.eq("АУП")]
    aup_total = float(op.loc[op.Группа == "АУП", "СЯЧ"].iloc[0])
    per_cat = per
    if len(aup):
        base = per[~per.op_group.eq("АУП")]
        aup = aup[~aup.tab.isin(base[base.v_syach].tab)]   # не считать дважды тех, кто на объекте
        extra = aup[["tab", "op_group", "cat", "sv_sk", "sv_tt", "montazh", "izol", "pto", "atu"]] \
            .assign(syach=aup_total / max(len(aup), 1), v_syach=True)
        per_cat = pd.concat([base, extra], ignore_index=True)
    cat = svod_cat(sch, per_cat)
    deff = build_def(nn, ck)

    ssch = float(ssch_manual) if ssch_manual else calc_ssch(sch, p_start, n_days)
    ck.add("Текучесть", f"ССЧ за 1–{n_days} число: {ssch:,.1f}"
                        + (" (задана вручную)" if ssch_manual else " (рассчитана по «Для СЧ»)"),
           1, level="Инфо")
    if data.get("prichiny") is not None and data.get("prichiny_sprav") is not None:
        tek, top, allr = build_tek(data["prichiny"], data["prichiny_sprav"], ssch, ck, p_start, p_end)
    else:
        tek = top = allr = None
        ck.add("Причины", "Нет файла «Причины» за месяц — текучесть и причины увольнений (слайды 9–10) "
                          "за этот месяц не посчитаны", 1, level="Ошибка")

    shch_path, shch_op, shch_cat = read_shch(folder, ck, srez)
    op = op.drop(columns="ШЧ", errors="ignore").merge(shch_op, on="Группа", how="left") if shch_op is not None \
        else op.assign(ШЧ=pd.NA)
    op["ШЕ"] = op["ШЧ"] - op["СЧ"]
    cat = cat.merge(shch_cat, on="Категория", how="left") if shch_cat is not None \
        else cat.assign(ШЧ=pd.NA)
    miss_op = op[op["ШЧ"].isna() & op["СЧ"].gt(0)]
    miss_cat = cat[cat["ШЧ"].isna() & cat["Категория"].ne("Итого")]
    ck.add("ШЧ", "Не найдена ШЧ для действующих ОП после сопоставления", len(miss_op), miss_op["Группа"], "Ошибка")
    ck.add("ШЧ", "Не найдена ШЧ для категорий после сопоставления", len(miss_cat), miss_cat["Категория"], "Ошибка")
    log(f"  ШЧ: источник {shch_path or 'не найден'}; месяц {srez:%m.%Y}; "
        f"пропущено ОП: {len(miss_op)}, категорий: {len(miss_cat)}")
    if shch_cat is not None:        # «Итого» ШЧ считаем сами, если отдел его не проставил
        i = cat.Категория == "Итого"
        if cat.loc[i, "ШЧ"].isna().all():
            cat.loc[i, "ШЧ"] = cat[cat.Категория.isin(C.CAT_TOP)]["ШЧ"].sum(min_count=len(C.CAT_TOP))

    if op["СЧ"].sum() != cat.loc[cat.Категория == "Итого", "СЧ"].iloc[0]:
        ck.add("Своды", "СЧ по ОП не равна СЧ по категориям", 1, level="Ошибка")

    params = pd.DataFrame({
        "Параметр": ["Отчётный месяц", "Дата среза", "N дней для СЯЧ", "Дней в месяце",
                     "Коэф. СЯЧ/СЧ для АУП", "ССЧ", "Движок чтения Excel", "Сформировано"]
                    + [f"Файл: {k}" for k in files] + ["Файл: ШЧ"],
        "Значение": [f"{MONTHS[srez.month-1]} {srez.year}", f"{srez:%d.%m.%Y}", n_days, dim,
                     round(ratio, 3), round(ssch, 1), ENGINE,
                     datetime.now().strftime("%d.%m.%Y %H:%M")]
                    + [f"{p.name} (шапка в строке {data[k].attrs['header_row']})"
                       for k, p in files.items()]
                    + [shch_path.name if shch_path else "не найден"],
    })
    keep_sch = ["tab", "fio", "dolzh", "podkat", "cat", "svarka", "op", "op_group", "funk",
                "blok_zgd", "d_priem", "d_uvol", "v_sch", "sv_sk", "sv_tt", "montazh",
                "izol", "pto", "atu"]
    op_show = with_totals(op, ["СЧ", "СЯЧ", "ШЧ", "ШЕ"])
    sheets = {
        "Параметры": params, "Проверки": ck.frame(), "Свод_ОП": op_show, "Свод_КАТ": cat,
        "ДЕФ": deff,
        "Текучесть": pd.DataFrame(list((tek or {}).items()), columns=["Показатель", "Значение"]),
        "Причины_ТОП": top if top is not None else pd.DataFrame(),
        "Причины_все": allr if allr is not None else pd.DataFrame(),
        "СЧ": sch[[c for c in keep_sch if c in sch]], "СЯЧ": per, "НН": nn,
        "Увольнения": data["prichiny"] if data.get("prichiny") is not None else pd.DataFrame(),
    }
    out = out_dir / f"Подготовка_{srez:%m.%Y}.xlsx"
    write_xlsx(out, sheets)
    lv = ck.frame().groupby("Уровень").size().to_dict()
    log(f"Подготовка сохранена: {out.name} ({time.time()-t0:.1f} c). Проверки: {lv}")
    return {"year": srez.year, "month": srez.month, "srez": srez, "op": op, "cat": cat,
            "def": deff, "tek": tek, "top": top, "checks": ck.frame(), "prep_path": out}


def main(argv=None):
    ap = argparse.ArgumentParser(description="Подготовка данных для отчёта блока по УП")
    ap.add_argument("--in", dest="inp", required=True, help="папка с выгрузками")
    ap.add_argument("--days", type=int, required=True, help="N дней для СЯЧ (обязательно)")
    ap.add_argument("--out", default=None)
    ap.add_argument("--date", default=None, help="дата среза ДД.ММ.ГГГГ (по умолчанию — из НН)")
    ap.add_argument("--aup-syach", type=float, default=None, help="СЯЧ АУП вручную")
    ap.add_argument("--ssch", type=float, default=None, help="ССЧ вручную")
    ap.add_argument("--hist", default=None, help="История.xlsx (для коэф. АУП)")
    a = ap.parse_args(argv)
    run(a.inp, a.days, a.out, a.date, a.aup_syach, a.ssch, a.hist)


if __name__ == "__main__":
    main()
