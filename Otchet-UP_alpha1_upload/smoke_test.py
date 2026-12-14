"""Автопроверка без персональных данных, в том числе внутри собранного EXE."""
from pathlib import Path
from tempfile import TemporaryDirectory


def run():
    import tkinter  # noqa: F401
    import pipeline  # noqa: F401
    import shch_template  # noqa: F401
    import loaders
    import pandas as pd
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches

    with TemporaryDirectory() as tmp:
        folder = Path(tmp)
        source = folder / 'Причины.xlsx'
        # Все имена и номера вымышлены. Пустой статус воспроизводит декабрьский сбой.
        with pd.ExcelWriter(source, engine='openpyxl') as writer:
            pd.DataFrame({'сотрудник': ['TEST-1'], 'ФИО': ['Тестовый сотрудник'],
                          'Причина по мнению HR': ['  тестовая причина  '],
                          'Статус': [None]}).to_excel(writer, sheet_name='Sheet1', index=False)
            pd.DataFrame({'Наименование': ['Тестовая причина'],
                          'ГСП_Исключить': ['входит']}).to_excel(writer, sheet_name='Причины', index=False)
        df = loaders.read_prichiny(source)
        assert 'status_tek' in df.columns and df.status_tek.isna().all()
        assert df.prichina.tolist() == ['ТЕСТОВАЯ ПРИЧИНА']
        sprav = loaders.read_sprav(source, folder, folder)
        assert sprav.prichina.tolist() == ['ТЕСТОВАЯ ПРИЧИНА']
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        data = CategoryChartData()
        data.categories = ['Тест']
        data.add_series('СЧ', [1])
        slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(5), Inches(3), data)
        target = folder / 'test.pptx'
        prs.save(target)
        assert list(Presentation(target).slides[0].shapes[0].chart.series[0].values) == [1.0]

        import build_pptx
        import history
        prs2 = Presentation()
        slide2 = prs2.slides.add_slide(prs2.slide_layouts[6])
        slide2.shapes.add_textbox(Inches(1), Inches(0), Inches(5), Inches(1)).text_frame.text = "Численность персонала"
        cd = CategoryChartData()
        cd.categories = ["ноябрь"]
        cd.add_series("ШЧ", [100])
        cd.add_series("СЧ", [60])
        cd.add_series("СЯЧ", [40])
        ch = slide2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(5), Inches(3), cd).chart
        ch.has_title = True
        ch.chart_title.text_frame.text = "АУП"
        tpl = folder / "previous.pptx"
        prs2.save(tpl)
        h = history.load(folder / "absent.xlsx")
        h["ОП"] = pd.DataFrame([{"Год": 2026, "Месяц_№": 11, "Группа": "АУП", "СЧ": 60, "СЯЧ": 45, "ШЧ": float("nan"), "ШЕ": float("nan")}])
        restored = build_pptx.restore_history(tpl, h, 2026, 12, lambda x: None)["ОП"].iloc[0]
        assert restored["ШЧ"] == 100 and restored["СЯЧ"] == 40 and restored["ШЕ"] == 40
        assert build_pptx.keep_past(ch, ["ноябрь", "декабрь"], [("ШЧ", [None, 110])], 12) == [("ШЧ", [100.0, 110])]

        import config as C
        import prepare
        import reason_reference
        from unittest.mock import patch
        import os
        assert C.PROD_EXCLUDE == {"АУП"}
        assert loaders.op_group(pd.Series(["ОП Новый Уренгой", "ОП Новый Уренгой – Основное"])).tolist() == ["ОП Новый Уренгой", "АУП"]
        with patch.dict(os.environ, {"LOCALAPPDATA": str(folder)}):
            reference = folder / "Причины.xlsx"
            assert reason_reference.import_reference(reference) == 1
            assert reason_reference.load_reference(folder).status_tek.tolist() == ["Входит"]
        reasons = [f"ПРИЧИНА {i:02d}" for i in range(35)]
        pr = pd.DataFrame({"tab": [str(i) for i in range(36)], "prichina": reasons + [None],
                           "status_tek": [None] * 36, "d_uvol": pd.Timestamp("2026-12-01")})
        pr.attrs["source"] = "synthetic"
        ref = pd.DataFrame({"prichina": reasons, "status_tek": ["Входит"] * 35})
        tek, top, allr = prepare.build_tek(pr, ref, 100, prepare.Checks(), pd.Timestamp("2026-12-01"), pd.Timestamp("2026-12-31"))
        assert len(top) == 32 and len(allr) == 36 and tek["Общий, чел."] == 36
        assert top["Статус"].eq("Входит").all()
        assert abs(top["%"].sum() - 32/36) < 1e-9


if __name__ == '__main__':
    run()
    print('Smoke test: OK')
