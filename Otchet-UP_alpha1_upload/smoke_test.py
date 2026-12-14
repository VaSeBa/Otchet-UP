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

        # Alpha 4: month palette, turnover table and percentage formatting.
        from pptx.enum.dml import MSO_THEME_COLOR
        from openpyxl import Workbook, load_workbook
        import excel_reports
        prs4 = Presentation()
        slide4 = prs4.slides.add_slide(prs4.slide_layouts[6])
        data4 = CategoryChartData()
        data4.categories = ["Итого"]
        for name in build_pptx.MON_CAP:
            data4.add_series(name, [100])
        chart4 = slide4.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(5), Inches(3), data4).chart
        build_pptx.color_months(chart4)
        assert len({str(s.format.fill.fore_color.rgb) for s in chart4.series}) == 12
        table_shape = slide4.shapes.add_table(5, 2, Inches(1), Inches(4), Inches(5), Inches(2))
        table = table_shape.table
        for r, label in enumerate(["Коэффициент текучести", "Общий, %", "Общий, чел.", "Чистый, %", "Чистый, чел.\n"]):
            table.cell(r, 0).text = label
        table.cell(0, 1).text = "Ноябрь"
        df_tek = pd.DataFrame({"Месяц_№": [11, 12], "Общий, %": [0.05, 0.0297],
                               "Общий, чел.": [50, 293], "Чистый, %": [0.04, 0.0235],
                               "Чистый, чел.": [40, 232]})
        build_pptx.update_turnover_table([table_shape], df_tek, 12)
        assert [table.cell(r, 2).text for r in range(5)] == ["Декабрь","2,97%","293","2,35%","232"]
        reason_data = CategoryChartData()
        reason_data.categories = ["Тест"]
        reason_data.add_series("Количество", [3])
        reason_data.add_series("%", [0.12])
        reason_ch = slide4.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(1), Inches(1), Inches(5), Inches(3), reason_data).chart
        build_pptx.fill_chart(reason_ch, ["Тест"], [("Количество",[3]),("%",[0.12])], "0", {"%":"0.00%"})
        build_pptx.reason_formats(reason_ch)
        assert reason_ch.series[1].data_labels.number_format == "0.00%"
        assert not reason_ch.series[1].data_labels.number_format_is_linked
        assert reason_ch.series[0].data_labels.number_format == "0"
        assert reason_ch.series[1].values == (0.12,)

        # Excel: write only copies, preserve formulas and unrelated historical values.
        wb = Workbook()
        base = wb.active
        base.title = "база"
        base.append(["Январь"])
        base.cell(19,1,"Месяц")
        base.cell(19,2,"Обособленное подразделение")
        for col, val in enumerate(["СЧ","СЯЧ","ШЧ","ШЕ"],3):
            base.cell(19,col,val)
        for col,val in enumerate(["ноябрь","АУП",60,40,100,"=E20-C20"],1):
            base.cell(20,col,val)
        for col,val in enumerate(["декабрь","АУП",None,None,110,None],1):
            if val is not None: base.cell(21,col,val)
        src13 = folder / "!Слайд 1-3.xlsx"
        wb.save(src13)
        op = pd.DataFrame([{"Группа":"АУП","СЧ":62,"СЯЧ":42,"ШЧ":110}])
        dst13 = folder / "copy13.xlsx"
        excel_reports.fill_13(src13,dst13,{"month":12,"op":op})
        w = load_workbook(dst13,data_only=False)
        assert w["база"]["C21"].value == 62 and w["база"]["D21"].value == 42
        assert w["база"]["E21"].value == 110 and w["база"]["F21"].value == "=E21-C21"
        assert w["база"]["C20"].value == 60
        w.close()
        w = load_workbook(dst13,data_only=True)
        assert w["база"]["F21"].value == 48
        w.close()
        w = load_workbook(src13,data_only=True)
        assert w["база"]["C21"].value is None
        w.close()

        wb = Workbook()
        wb.remove(wb.active)
        for name in ["! СЧ КАТ","! СЯЧ КАТ","! ШР КАТ","!ДЕФ","КОЭФ","!Текучесть"]:
            wb.create_sheet(name)
        cats = ["Основные", "в т.ч. Сварщики СК", "в т.ч. Сварщики ТТ", "в т.ч. Монтажники",
                "в т.ч. Изолировщики", "Вспомогательные","Водители","Машинисты","Линейные руководители",
                "РСС","в т.ч. ПТО","в т.ч. АТУ ИТР","Итого"]
        for name in ["! СЧ КАТ","! СЯЧ КАТ","! ШР КАТ"]:
            sh = wb[name]
            sh.append(["Подкатегория","Ноябрь","Декабрь"])
            for cat in cats:
                sh.append([cat, 10, 20 if name == "! ШР КАТ" else None])
        sh = wb["!ДЕФ"]
        sh.append(["Профессия","Постоянно","Отсутствуют","Уважительно","Неуважительно","Всего"])
        sh.append(["Тест","=F2-C2",1,1,"=C2-D2",5])
        sh = wb["КОЭФ"]
        sh.append(["Коэффициент","Ноябрь","Декабрь"])
        sh.append(["Общий",0.05,None]); sh.append(["Чистый",0.04,None])
        sh = wb["!Текучесть"]
        sh.append(["причина увольнения","количество","%","всего:",100])
        for _ in range(32): sh.append(["Старая",1,0.01])
        src48 = folder / "!Слайд 4-8.xlsx"; wb.save(src48)
        dst48 = folder / "copy48.xlsx"
        catdf = pd.DataFrame({"Категория":cats,"СЧ":[1]*12+[6],"СЯЧ":[2]*12+[12],"ШЧ":[20]*13})
        deff = pd.DataFrame([["Тест",8,2,1,1,10]], columns=["Профессия","Постоянно","Отсутствуют","Уважительно","Неуважительно","Всего"])
        res48 = {"month":12,"cat":catdf,"def":deff,"tek":{"Общий, %":0.03,"Чистый, %":0.02,"Общий, чел.":10},
                 "top":pd.DataFrame({"причина увольнения":["Тест"],"количество":[3],"%":[0.3]})}
        excel_reports.fill_48(src48,dst48,res48)
        w = load_workbook(dst48,data_only=False)
        assert w["! СЧ КАТ"]["C2"].value == 1 and w["! СЯЧ КАТ"]["C2"].value == 2
        assert w["! ШР КАТ"]["C2"].value == 20 and w["! СЧ КАТ"]["B2"].value == 10
        assert w["!ДЕФ"]["B2"].value == "=F2-C2"
        assert w["!Текучесть"]["C2"].value == "=B2/$E$1" and w["!Текучесть"]["A3"].value is None
        w.close()
        w = load_workbook(dst48,data_only=True)
        assert w["! СЧ КАТ"]["C14"].value == 6 and w["!Текучесть"]["C2"].value == 0.3
        w.close()


if __name__ == '__main__':
    run()
    print('Smoke test: OK')
