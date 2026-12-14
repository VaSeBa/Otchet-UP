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


if __name__ == '__main__':
    run()
    print('Smoke test: OK')
