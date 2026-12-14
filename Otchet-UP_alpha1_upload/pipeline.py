# -*- coding: utf-8 -*-
"""Полный цикл: выгрузки → подготовка → история → презентация."""
import shutil
from pathlib import Path

import build_pptx
import history
import prepare


def run(folder, n_days, template, hist_path, out_dir=None, date=None,
        aup_syach=None, ssch=None, log=print):
    folder = Path(folder)
    out_dir = Path(out_dir) if out_dir else folder
    out_dir.mkdir(parents=True, exist_ok=True)
    hist_path = Path(hist_path)

    log("1/3 Подготовка данных…")
    res = prepare.run(folder, n_days, out_dir, date, aup_syach, ssch,
                      hist_path if hist_path.exists() else None, log)

    log("2/3 Обновление истории…")
    if hist_path.exists():                       # резервная копия перед записью
        shutil.copy2(hist_path, hist_path.with_suffix(".bak.xlsx"))
    h = history.update(hist_path, res)
    hy = history.year_slice(h, res["year"], res["month"])

    log("3/3 Сборка презентации…")
    out = out_dir / build_pptx.report_name(res["month"], res["year"])
    build_pptx.build(template, out, hy, res, log)
    errs = (res["checks"]["Уровень"] == "Ошибка").sum()
    log(f"Готово: {out.name}" + (f"  — ошибок в данных: {errs}, см. лист «Проверки» в "
                                 f"{res['prep_path'].name}" if errs else ""))
    return out, res["prep_path"]
