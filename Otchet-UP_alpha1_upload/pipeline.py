# -*- coding: utf-8 -*-
"""Полный цикл: выгрузки → подготовка → история → презентация."""
import shutil
from datetime import datetime
from tempfile import NamedTemporaryFile
from pathlib import Path

import build_pptx
import history
import prepare
import excel_reports


def run(folder, n_days, template, hist_path, out_dir=None, date=None,
        aup_syach=None, ssch=None, log=print, fill_excel=True):
    folder = Path(folder)
    out_dir = Path(out_dir) if out_dir else folder
    out_dir.mkdir(parents=True, exist_ok=True)
    hist_path = Path(hist_path) if hist_path else out_dir / "История.xlsx"

    log("1/4 Подготовка данных…")
    res = prepare.run(folder, n_days, out_dir, date, aup_syach, ssch,
                      hist_path if hist_path.exists() else None, log)

    log("2/4 Обновление истории…")
    prior = build_pptx.restore_history(template, history.load(hist_path), res["year"], res["month"], log)
    h = history.update(hist_path, res, prior=prior, save=False)
    hy = history.year_slice(h, res["year"], res["month"])

    log("3/4 Сборка презентации…")
    out = out_dir / build_pptx.report_name(res["month"], res["year"])
    if out.resolve() == Path(template).resolve():
        out = out.with_name(out.stem + "_новый.pptx")
    build_pptx.build(template, out, hy, res, log)
    # Сохраняем историю только после успешной сборки; резервные копии не затираем.
    if hist_path.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        shutil.copy2(hist_path, hist_path.with_name(hist_path.stem + "." + stamp + ".bak.xlsx"))
    with NamedTemporaryFile(suffix=".xlsx", dir=hist_path.parent, delete=False) as tmp:
        temp_path = Path(tmp.name)
    try:
        history.write(temp_path, h)
        temp_path.replace(hist_path)
    finally:
        temp_path.unlink(missing_ok=True)
    if fill_excel:
        log("4/4 Дозаполнение копий рабочих Excel…")
        excel_reports.run(folder, out_dir, res, log)
    errs = (res["checks"]["Уровень"] == "Ошибка").sum()
    log(f"Готово: {out.name}" + (f"  — ошибок в данных: {errs}, см. лист «Проверки» в "
                                 f"{res['prep_path'].name}" if errs else ""))
    return out, res["prep_path"]
