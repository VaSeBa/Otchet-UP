# -*- coding: utf-8 -*-
"""
Этап 3. Обновление презентации по шаблону.

Берёт прошлую презентацию как шаблон, находит диаграммы по заголовкам и слайды по
названиям, подставляет данные из История.xlsx и расчёта месяца. Оформление диаграмм
(цвета, подписи, шрифты) остаётся шаблонным; внешние связи на «!Слайд 1-3.xlsx»
удаляются, данные встраиваются в саму презентацию.
"""
import copy
import re

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.dml.color import RGBColor

import config as C

MON_LOW = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август",
           "сентябрь", "октябрь", "ноябрь", "декабрь"]
MON_CAP = [m.capitalize() for m in MON_LOW]
MON_GEN = ["ЯНВАРЬ", "ФЕВРАЛЬ", "МАРТ", "АПРЕЛЬ", "МАЙ", "ИЮНЬ", "ИЮЛЬ", "АВГУСТ",
           "СЕНТЯБРЬ", "ОКТЯБРЬ", "НОЯБРЬ", "ДЕКАБРЬ"]

# Заголовок диаграммы на слайдах 1–4 → группа в истории
TITLE_TO_GROUP = {"ооо гсп-2": "Все", "ауп": "АУП",
                  "производственные обособленные подразделения": "Производственные"}

NS_C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def norm(s):
    return re.sub(r"\s+", " ", str(s).replace('"', "").replace("«", "").replace("»", "")).strip().lower()


# ---------------------------------------------------------------------------
# Низкоуровневые помощники
# ---------------------------------------------------------------------------
def detach_external(chart):
    """Удаляет ссылку диаграммы на внешний Excel-файл, чтобы replace_data встроил данные."""
    part = chart.part
    ext = part._element.find(f"{NS_C}externalData")
    if ext is not None:
        rid = ext.get(f"{NS_R}id")
        part._element.remove(ext)
        if rid in part.rels:
            part.drop_rel(rid) if hasattr(part, "drop_rel") else part.rels.pop(rid)


def fill_chart(chart, categories, series, number_format="General", series_formats=None):
    """series: список (имя, значения). None = пустая точка (как было у ШЧ за август)."""
    detach_external(chart)
    cd = CategoryChartData(number_format=number_format)
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, [None if (v is None or pd.isna(v)) else float(v) for v in vals],
                      number_format=(series_formats or {}).get(name, number_format))
    chart.replace_data(cd)


def set_cell(cell, text):
    """Меняет текст ячейки таблицы, сохраняя шрифт первого фрагмента."""
    tf = cell.text_frame
    p = tf.paragraphs[0]
    for extra in tf.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run().text = text


def resize_table_cols(table, n_cols):
    """Добавляет/убирает столбцы (копией последнего) и делит ширину поровну,
    сохраняя ширину первого столбца и общую ширину таблицы."""
    tbl = table._tbl
    grid = tbl.tblGrid
    cols = grid.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}gridCol")
    total = sum(int(c.get("w")) for c in cols)
    first = int(cols[0].get("w"))
    while len(cols) < n_cols:
        grid.append(copy.deepcopy(cols[-1]))
        for tr in tbl.tr_lst:
            tr.append(copy.deepcopy(tr.tc_lst[-1]))
        cols = grid.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}gridCol")
    while len(cols) > n_cols:
        grid.remove(cols[-1])
        for tr in tbl.tr_lst:
            tr.remove(tr.tc_lst[-1])
        cols = grid.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}gridCol")
    rest = (total - first) // (n_cols - 1)
    for c in cols[1:]:
        c.set("w", str(rest))


def pct(v):
    return "" if v is None or pd.isna(v) else f"{v * 100:.2f}%".replace(".", ",")


def num(v):
    return "" if v is None or pd.isna(v) else f"{int(round(v))}"


def slide_title(slide):
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = norm(sh.text_frame.text)
            if len(t) > 3 and not t.startswith("департамент") and not t.startswith("сч –"):
                return t
    return ""


# ---------------------------------------------------------------------------
# Данные из истории
# ---------------------------------------------------------------------------
def op_series(h_op, group):
    """ШЧ/СЧ/СЯЧ по месяцам для группы (включая «Все» и «Производственные»)."""
    df = h_op.copy()
    for c in ["ШЧ", "СЧ", "СЯЧ"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    if group in ("Все", "Производственные"):
        src = df if group == "Все" else df[~df["Группа"].isin(C.PROD_EXCLUDE)]
        g = src.groupby("Месяц_№")[["ШЧ", "СЧ", "СЯЧ"]].sum(min_count=1)
    else:
        g = df[df["Группа"] == group].set_index("Месяц_№")[["ШЧ", "СЧ", "СЯЧ"]]
    g = g[(g["СЧ"].fillna(0) > 0) | (g["ШЧ"].fillna(0) > 0)].sort_index()
    return g


def restore_history(template, h, year, month, log=print):
    """Предыдущие месяцы: заполненные значения утверждённого шаблона приоритетны."""
    if month == 1:
        return h
    prs = Presentation(template)
    changed = 0

    def put(sheet, key, label, m, values):
        nonlocal changed
        if not m or m >= month:
            return
        values = {k: v for k, v in values.items() if v is not None and not pd.isna(v)}
        if not values:
            return
        df = h[sheet]
        ident = {"Год": year, "Месяц_№": m}
        if key:
            ident[key] = label
        if not df.empty and all(k in df for k in ident):
            mask = pd.Series(True, index=df.index)
            for k, v in ident.items():
                mask &= df[k].eq(v)
            ids = df.index[mask]
        else:
            ids = []
        if len(ids) == 0:
            h[sheet] = pd.concat([df, pd.DataFrame([{**ident, **values}])], ignore_index=True)
            changed += len(values)
            return
        for k, v in values.items():
            if k not in df:
                df[k] = float("nan")
            for i in ids:
                old = df.at[i, k]
                if pd.isna(old) or old != v:
                    df.at[i, k] = v
                    changed += 1
                    if sheet == "Текучесть" and k.endswith("%") and "ССЧ" in df:
                        df.at[i, "ССЧ"] = float("nan")
        if sheet == "ОП" and all(k in df for k in ("ШЧ", "СЧ", "ШЕ")):
            df.loc[ids, "ШЕ"] = df.loc[ids, "ШЧ"] - df.loc[ids, "СЧ"]

    def mon(label):
        t = norm(label)
        return MON_LOW.index(t) + 1 if t in MON_LOW else None

    for slide in prs.slides:
        title = slide_title(slide)
        charts = [sh.chart for sh in slide.shapes if sh.has_chart]
        if title.startswith("численность персонала"):
            for ch in charts:
                t = norm(ch.chart_title.text_frame.text) if ch.has_title else ""
                group = next((g for g in C.OP_ORDER if norm(g) == t), None)
                if not group:
                    continue
                for i, label in enumerate(ch.plots[0].categories):
                    vals = {s.name.strip(): s.values[i] for s in ch.plots[0].series
                            if s.name.strip() in ("ШЧ", "СЧ", "СЯЧ")}
                    put("ОП", "Группа", group, mon(label), vals)
        elif "по категории персонала" in title and charts:
            metric = ("СЧ" if title.startswith("списочная") else
                      "СЯЧ" if title.startswith("среднеявочная") else "ШЧ")
            ch = charts[0]
            for s in ch.plots[0].series:
                for i, label in enumerate(ch.plots[0].categories):
                    put("КАТ", "Категория", " ".join(str(label).split()), mon(s.name),
                        {metric: s.values[i]})
        elif title.startswith("текучесть персонала"):
            for sh in slide.shapes:
                if not sh.has_table:
                    continue
                tb = sh.table
                for j in range(1, len(tb.columns)):
                    vals = {}
                    for i in range(1, len(tb.rows)):
                        k = tb.cell(i, 0).text.strip()
                        if k not in ("Общий, %", "Общий, чел.", "Чистый, %", "Чистый, чел."):
                            continue
                        raw = tb.cell(i, j).text.replace("%", "").replace(" ", "").replace(",", ".")
                        try:
                            vals[k] = float(raw) / (100 if k.endswith("%") else 1)
                        except ValueError:
                            pass
                    put("Текучесть", None, None, mon(tb.cell(0, j).text), vals)
    log(f"  История: восстановлено/уточнено значений прошлых месяцев из шаблона: {changed}")
    return h


def keep_past(chart, categories, series, month, month_axis=True):
    """Не пересчитывает уже показанные значения, включая исторические итоги."""
    old_cats = [norm(c) for c in chart.plots[0].categories]
    old_series = {norm(s.name): s.values for s in chart.plots[0].series}
    result = []
    for name, vals in series:
        vals = list(vals)
        prior = old_series.get(norm(name))
        if prior is not None:
            for i, label in enumerate(categories):
                t = norm(label if month_axis else name)
                if t in MON_LOW and MON_LOW.index(t) + 1 < month and norm(label) in old_cats:
                    value = prior[old_cats.index(norm(label))]
                    if value is not None and not pd.isna(value):
                        vals[i] = value
        result.append((name, vals))
    return result


# Один цвет на календарный месяц, одинаковый на слайдах 5–7.
MONTH_COLORS = ("4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47",
                "264478", "9E480E", "008C95", "7030A0", "C00000", "667A31")


def color_months(chart):
    for ser in chart.series:
        name = norm(ser.name)
        if name not in MON_LOW:
            continue
        for node in list(ser._element.findall(f"{NS_C}dPt")):
            ser._element.remove(node)
        fill = ser.format.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string(MONTH_COLORS[MON_LOW.index(name)])


def reason_formats(chart):
    for ser in chart.series:
        fmt = "0.00%" if "%" in ser.name else "0"
        # Старые индивидуальные подписи привязаны к позиции причины, не к причине.
        for labels in ser._element.findall(f"{NS_C}dLbls"):
            for node in list(labels.findall(f"{NS_C}dLbl")):
                labels.remove(node)
        ser.data_labels.number_format = fmt
        ser.data_labels.number_format_is_linked = False


def update_turnover_table(tables, data, month):
    table = next((sh.table for sh in tables
                  if "коэффициент текучести" in norm(sh.table.cell(0, 0).text)), None)
    if table is None:
        raise ValueError("Слайд текучести: верхняя таблица коэффициентов не найдена")
    rowmap = {"общий, %": ("Общий, %", pct), "общий, чел.": ("Общий, чел.", num),
              "чистый, %": ("Чистый, %", pct), "чистый, чел.": ("Чистый, чел.", num)}
    rows = {}
    for r in range(1, len(table.rows)):
        key = norm(table.cell(r, 0).text).rstrip(".")
        # Допускаем точку/пробел/перенос строки в подписи.
        match = next((k for k in rowmap if k.rstrip(".") == key), None)
        if match:
            rows[match] = r
    if len(rows) != 4:
        raise ValueError("Слайд текучести: не найдены все четыре строки верхней таблицы")
    months = data["Месяц_№"].tolist()
    if month not in months:
        raise ValueError("Нет данных текучести за отчётный месяц; слайд 9 не обновлён")
    resize_table_cols(table, len(months) + 1)
    for j, m in enumerate(months, 1):
        set_cell(table.cell(0, j), MON_CAP[m - 1])
    for key, r in rows.items():
        col, fmt = rowmap[key]
        for j, value in enumerate(data[col].tolist(), 1):
            cell = table.cell(r, j)
            expected = fmt(value)
            set_cell(cell, expected)
            if cell.text.strip() != expected:
                raise ValueError(f"Слайд 9: не записана ячейка {col}, месяц {months[j-1]}")
    j = months.index(month) + 1
    if any(not table.cell(r, j).text.strip() for r in rows.values()):
        raise ValueError("Слайд 9: отсутствуют значения текучести за текущий месяц")


def build(template, out_path, hist, res, log=print):
    """hist — словарь листов истории за год (history.year_slice), res — расчёт месяца."""
    prs = Presentation(template)
    h_op, h_cat, h_tek = hist["ОП"], hist["КАТ"], hist["Текучесть"]
    done = []

    for idx, slide in enumerate(prs.slides, 1):
        title = slide_title(slide)
        charts = [sh for sh in slide.shapes if sh.has_chart]
        tables = [sh for sh in slide.shapes if sh.has_table]

        # --- Слайды 1–4: ШЧ / СЧ / СЯЧ по группам ОП -------------------------
        if title.startswith("численность персонала"):
            for sh in charts:
                ch = sh.chart
                t = norm(ch.chart_title.text_frame.text) if ch.has_title else ""
                group = TITLE_TO_GROUP.get(t) or next(
                    (g for g in C.OP_ORDER if norm(g) == t), None)
                if group is None:
                    log(f"  ! слайд {idx}: диаграмма «{t}» не сопоставлена с группой ОП")
                    continue
                g = op_series(h_op, group)
                names = [s.name for s in ch.plots[0].series]      # « ШЧ», « СЧ», « СЯЧ»
                data = [(n, g[n.strip()].round(0).tolist()) for n in names]
                cats = [MON_LOW[m - 1] for m in g.index]
                fill_chart(ch, cats, data if group == "Производственные" else keep_past(ch, cats, data, res["month"]), "#,##0")
                done.append(f"{idx}: {group}")

        # --- Слайды 5–7: категории ------------------------------------------
        elif "по категории персонала" in title:
            metric = ("СЧ" if title.startswith("списочная") else
                      "СЯЧ" if title.startswith("среднеявочная") else "ШЧ")
            ch = charts[0].chart
            cats_tpl = list(ch.plots[0].categories)                # подписи как в шаблоне
            months = sorted(h_cat["Месяц_№"].unique())
            series = []
            for m in months:
                part = h_cat[h_cat["Месяц_№"] == m].set_index("Категория")[metric]
                vals = [part.get(" ".join(c.split()), None) for c in cats_tpl]
                if all(v is None or pd.isna(v) for v in vals):
                    continue
                series.append((MON_CAP[m - 1], vals))
            fill_chart(ch, cats_tpl, keep_past(ch, cats_tpl, series, res["month"], False), "#,##0")
            color_months(ch)
            done.append(f"{idx}: {metric} по категориям ({len(series)} мес.)")

        # --- Слайд 8: дефицитные профессии ------------------------------------
        elif title.startswith("статус в разрезе дефицитных"):
            d = res["def"].set_index("Профессия")
            tb = tables[0].table
            cols = list(d.columns)
            for r in range(1, len(tb.rows)):
                prof = tb.cell(r, 0).text.strip()
                if prof in d.index:
                    for j, col in enumerate(cols, 1):
                        set_cell(tb.cell(r, j), num(d.loc[prof, col]))
            ch = charts[0].chart
            cats = [c for c in ch.plots[0].categories]
            data = []
            for s in ch.plots[0].series:
                col = next((c for c in cols if norm(c) == norm(s.name)), None)
                data.append((s.name, [d.loc[c, col] if (col and c in d.index) else None
                                      for c in cats]))
            fill_chart(ch, cats, data, "#,##0")
            done.append(f"{idx}: ДЕФ")

        # --- Слайд 9: текучесть -----------------------------------------------
        elif title.startswith("текучесть персонала"):
            t = h_tek.sort_values("Месяц_№")
            months = t["Месяц_№"].tolist()
            if res["tek"] is None:
                raise ValueError("Нет расчёта текучести за текущий месяц")
            update_turnover_table(tables, t, res["month"])
            ch = charts[0].chart
            data = []
            for s in ch.plots[0].series:
                col = "Общий, %" if norm(s.name).startswith("общий") else "Чистый, %"
                data.append((s.name, t[col].tolist()))
            cats = [MON_CAP[m - 1] for m in months]
            fill_chart(ch, cats, keep_past(ch, cats, data, res["month"]), "0.00%")
            done.append(f"{idx}: текучесть ({len(months)} мес.)")

        # --- Слайд 10: причины ------------------------------------------------
        elif title.startswith("причины увольнений"):
            top = res["top"]
            if top is None:
                log(f"  ! слайд {idx}: нет файла «Причины» — причины увольнений НЕ обновлены "
                    f"(на слайде данные прошлого месяца)")
                continue
            ch = charts[0].chart
            names = [s.name for s in ch.plots[0].series]
            data = [(names[0], top["количество"].tolist())]
            if len(names) > 1:
                data.append((names[1], top["%"].tolist()))
            fill_chart(ch, top["причина увольнения"].tolist(), data, "0",
                       series_formats={name: ("0.00%" if "%" in name else "0") for name in names})
            reason_formats(ch)
            ser = ch.series[0]
            for node in list(ser._element.findall(f"{NS_C}dPt")):
                ser._element.remove(node)
            for i, st in enumerate(top["Статус"]):
                f = ser.points[i].format.fill
                f.solid()
                if st == "Входит":
                    f.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_2
                elif st == "Не входит":
                    f.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
                else:
                    f.fore_color.rgb = RGBColor(150, 150, 150)
            done.append(f"{idx}: причины (топ-{len(top)})")

    prs.save(out_path)
    log("  обновлены слайды: " + "; ".join(done))
    return out_path


def report_name(month, year):
    return f"Отчет блока по УП за {MON_GEN[month - 1]} {year}.pptx"
