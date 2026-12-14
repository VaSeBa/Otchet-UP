# -*- coding: utf-8 -*-
"""Дозаполнение копий рабочих книг. ZIP/XML сохраняет сводные, формулы,
кэш старых формул, диаграммы и оформление без пересохранения книги openpyxl."""
import posixpath
from pathlib import Path
from zipfile import ZipFile
from tempfile import NamedTemporaryFile
from lxml import etree as E
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
import pandas as pd
from build_pptx import MON_LOW
from loaders import _norm_name

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
XML = "{http://www.w3.org/XML/1998/namespace}"


def norm(x):
    return " ".join(str(x or "").split()).casefold()


def xml_bytes(root):
    return E.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


class Book:
    def __init__(self, source):
        self.source = Path(source)
        self.wb = load_workbook(source, read_only=True, data_only=False)
        with ZipFile(source) as z:
            self.workbook = E.fromstring(z.read("xl/workbook.xml"))
            rels = self.relations(z, "xl/workbook.xml")
            self.paths = {s.get("name"): rels[s.get(REL + "id")]
                          for s in self.workbook.findall(NS + "sheets/" + NS + "sheet")}
            self.roots = {}
        self.extra = {}

    @staticmethod
    def relations(z, part):
        d, n = posixpath.split(part)
        relpart = posixpath.join(d, "_rels", n + ".rels")
        if relpart not in z.namelist():
            return {}
        root = E.fromstring(z.read(relpart))
        return {r.get("Id"): (r.get("Target").lstrip("/") if r.get("Target").startswith("/")
                              else posixpath.normpath(posixpath.join(d, r.get("Target"))))
                for r in root if r.get("TargetMode") != "External"}

    def sheet(self, name):
        part = self.paths[name]
        if part not in self.roots:
            with ZipFile(self.source) as z:
                self.roots[part] = E.fromstring(z.read(part))
        return self.roots[part]

    def put(self, sheet, row, col, value, formula=None, style_from=None):
        root = self.sheet(sheet)
        data = root.find(NS + "sheetData")
        r = data.find(NS + f"row[@r='{row}']")
        if r is None:
            r = E.Element(NS + "row", r=str(row))
            later = next((x for x in data if int(x.get("r", "0")) > row), None)
            data.insert(data.index(later), r) if later is not None else data.append(r)
        addr = f"{get_column_letter(col)}{row}"
        c = r.find(NS + f"c[@r='{addr}']")
        if c is None:
            c = E.Element(NS + "c", r=addr)
            later = next((x for x in r.findall(NS+"c")
                          if column_index_from_string(x.get("r").rstrip("0123456789")) > col), None)
            r.insert(r.index(later), c) if later is not None else r.append(c)
            if style_from:
                rr, cc = style_from
                other = data.find(NS + f"row[@r='{rr}']/" + NS + f"c[@r='{get_column_letter(cc)}{rr}']")
                if other is not None and other.get("s") is not None:
                    c.set("s", other.get("s"))
        for child in list(c):
            if child.tag in (NS+"v", NS+"f", NS+"is"):
                c.remove(child)
        c.attrib.pop("t", None)
        if value is None or pd.isna(value):
            return
        if formula:
            E.SubElement(c, NS+"f").text = formula.lstrip("=")
        if isinstance(value, str) and formula is None:
            c.set("t", "inlineStr")
            E.SubElement(E.SubElement(c, NS+"is"), NS+"t", {XML+"space": "preserve"}).text = value
        else:
            E.SubElement(c, NS+"v").text = str(float(value))

    def pivot_refresh(self, last_row):
        # Сохраняем все исходные сводные и кэши, расширяем источник до нового месяца.
        with ZipFile(self.source) as z:
            rels = self.relations(z, "xl/workbook.xml")
            caches = {}
            for node in self.workbook.findall(NS+"pivotCaches/"+NS+"pivotCache"):
                path = rels[node.get(REL+"id")]
                cache = E.fromstring(z.read(path))
                src = cache.find(NS+"cacheSource/"+NS+"worksheetSource")
                if src is not None and src.get("sheet") == "база":
                    src.set("ref", f"A19:F{last_row}")
                    cache.set("refreshOnLoad", "1")
                    self.extra[path] = xml_bytes(cache)
                    caches[node.get("cacheId")] = cache
            # Известные ошибки фильтров: ПП исключало Новый Уренгой,
            # лист ХНГКМ был отфильтрован по Ямалу.
            for sheet, target in (("ПП", None), ("Ямал (ХНГКМ)", "ОП Харасавэйское")):
                if sheet not in self.paths:
                    continue
                for part in self.relations(z, self.paths[sheet]).values():
                    if not part.startswith("xl/pivotTables/"):
                        continue
                    root = E.fromstring(z.read(part))
                    cache = caches.get(root.get("cacheId"))
                    if cache is None:
                        continue
                    fields = cache.find(NS+"cacheFields")
                    shared = fields[1].find(NS+"sharedItems")
                    items = root.find(NS+"pivotFields")[1].find(NS+"items")
                    if shared is None or items is None:
                        continue
                    for item in items:
                        x = item.get("x")
                        if x is None:
                            continue
                        label = norm(shared[int(x)].get("v"))
                        hidden = label == "ауп" if target is None else label != norm(target)
                        if hidden:
                            item.set("h", "1")
                        else:
                            item.attrib.pop("h", None)
                    page = root.find(NS+"pageFields/"+NS+"pageField")
                    if page is not None:
                        page.attrib.pop("item", None)
                    root.find(NS+"pivotFields")[1].set("multipleItemSelectionAllowed", "1")
                    self.extra[part] = xml_bytes(root)

    def save(self, target):
        target = Path(target)
        if target.resolve() == self.source.resolve():
            raise ValueError("Нельзя перезаписывать исходную рабочую книгу")
        target.parent.mkdir(parents=True, exist_ok=True)
        calc = self.workbook.find(NS+"calcPr")
        if calc is not None:
            calc.set("fullCalcOnLoad", "1")
            calc.set("forceFullCalc", "1")
        changes = {p: xml_bytes(r) for p, r in self.roots.items()}
        changes.update(self.extra)
        changes["xl/workbook.xml"] = xml_bytes(self.workbook)
        self.wb.close()
        with NamedTemporaryFile(dir=target.parent, suffix=".xlsx", delete=False) as t:
            tmp = Path(t.name)
        try:
            with ZipFile(self.source) as src, ZipFile(tmp, "w") as dest:
                for info in src.infolist():
                    dest.writestr(info, changes.get(info.filename, src.read(info.filename)))
            tmp.replace(target)
        finally:
            tmp.unlink(missing_ok=True)


def by_label(frame, key):
    return {norm(row[key]): row for row in frame.to_dict("records")}


def month_col(ws, month):
    found = [i for i, cell in enumerate(next(ws.values), 1)
             if norm(cell) == month]
    if len(found) != 1:
        raise ValueError(f"Лист {ws.title}: не найден единственный столбец {month}")
    return found[0]


def fill_13(source, target, res, log=print):
    book = Book(source)
    ws = book.wb["база"]
    month = MON_LOW[res["month"]-1]
    rows = list(ws.values)
    op = by_label(res["op"], "Группа")
    matched = set()
    last = 0
    for r, values in enumerate(rows, 1):
        if r < 20 or norm(values[0]) not in MON_LOW:
            continue
        last = r
        if norm(values[0]) != month:
            continue
        group = norm(values[1])
        if group not in op:
            log(f"  ! {source.name}: нет расчёта для {values[1]}")
            continue
        if group in matched:
            raise ValueError(f"{source.name}: повтор группы {values[1]} за {month}")
        matched.add(group)
        rec = op[group]
        for col, metric in ((3,"СЧ"),(4,"СЯЧ")):
            book.put("база", r, col, rec[metric], style_from=(r-1,col))
        # ШЧ (E) оставляем как получено от отдела; ШЕ — разность E-C.
        if pd.notna(rec["ШЧ"]) and pd.notna(rec["СЧ"]):
            book.put("база", r, 6, rec["ШЧ"]-rec["СЧ"], f"E{r}-C{r}")
    required = {k for k,v in op.items() if v["СЧ"] > 0 and k not in ("все","производственные","итого")}
    if not matched or required - matched:
        raise ValueError(f"{source.name}: нет строк {month} для групп: {', '.join(sorted(required-matched))}")
    book.pivot_refresh(last)
    book.save(target)
    log(f"  {target.name}: заполнено групп {len(matched)}; сводные обновятся при открытии Excel")


def fill_48(source, target, res, log=print):
    book = Book(source)
    month = MON_LOW[res["month"]-1]
    cats = by_label(res["cat"], "Категория")
    for sheet, metric in (("! СЧ КАТ","СЧ"),("! СЯЧ КАТ","СЯЧ")):
        ws = book.wb[sheet]
        col = month_col(ws, month)
        matched = set()
        for r, values in enumerate(ws.values, 1):
            label = norm(values[0])
            if r == 1 or label not in cats:
                continue
            rec = cats[label]
            if label in matched:
                raise ValueError(f"{sheet}: повтор категории {values[0]}")
            matched.add(label)
            # Итоговая формула в исходном файле сохраняется. Для пустого месяца создаём аналог.
            formula = values[col-1] if isinstance(values[col-1],str) and values[col-1].startswith("=") else None
            if label == "итого" and formula is None:
                letter = get_column_letter(col)
                formula = f"SUM({letter}2,{letter}7:{letter}11)"
            book.put(sheet, r, col, rec[metric], formula, (r,max(2,col-1)))
        if set(cats)-matched:
            raise ValueError(f"{sheet}: отсутствуют категории {set(cats)-matched}")
    # ШР КАТ намеренно не редактируем.
    ws = book.wb["!ДЕФ"]
    defs = by_label(res["def"], "Профессия")
    keys = list(res["def"].columns)[1:]
    for r, values in enumerate(ws.values, 1):
        label = norm(values[0])
        if r == 1 or label not in defs:
            continue
        for col, key in enumerate(keys, 2):
            old = values[col-1]
            formula = old if isinstance(old,str) and old.startswith("=") else None
            book.put("!ДЕФ", r, col, defs[label][key], formula)
    if res["tek"] is not None:
        col = month_col(book.wb["КОЭФ"], month)
        for r, key in ((2,"Общий, %"),(3,"Чистый, %")):
            book.put("КОЭФ", r, col, res["tek"][key], style_from=(r,max(2,col-1)))
        if res["top"] is not None:
            total = res["tek"]["Общий, чел."]
            book.put("!Текучесть", 1, 5, total)
            top = res["top"].head(32).to_dict("records")
            for i in range(32):
                r = i+2
                rec = top[i] if i < len(top) else {}
                for c, key in ((1,"причина увольнения"),(2,"количество"),(3,"%")):
                    book.put("!Текучесть", r, c, rec.get(key),
                             f"B{r}/$E$1" if c == 3 and rec and total else None)
    book.save(target)
    log(f"  {target.name}: заполнены СЧ, СЯЧ, ДЕФ, КОЭФ и причины; ШР КАТ сохранена")


def run(folder, out_dir, res, log=print):
    folder = Path(folder)
    dest = Path(out_dir) / f"Рабочие_Excel_{res['month']:02d}.{res['year']}"
    for mask, fn in (("слайд 1-3",fill_13),("слайд 4-8",fill_48)):
        hits = [p for p in folder.glob("*.xlsx") if not p.name.startswith("~$")
                and mask in _norm_name(p.stem)]
        if not hits:
            log(f"  ! Не найден {mask}; рабочая копия не создана")
            continue
        src = max(hits, key=lambda p:p.stat().st_mtime)
        try:
            fn(src, dest/src.name, res, log)
        except Exception as exc:
            log(f"  ! Не удалось дозаполнить {src.name}: {exc}")
    return dest
