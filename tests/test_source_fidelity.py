"""Отзыв сметчицы 07.10: строки исходника не удалять, настройки печати не менять."""
from __future__ import annotations

import openpyxl
import pytest
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

from config import Config
from render import convert

OBJ = "Капитальный ремонт условной тепловой сети от точки А до точки Б в городе N"
HEAD = [
    ("СМЕТА № 01.03",), ("на изыскательские работы",), (OBJ,),
    ("Заказчик",), (None, "Заказчик"), ("Проектная организация",), (None, "Проект"),
    ("№ пп", "Наименование", "Обоснование", "Расчет", "Стоимость"), ("1", "2", "3", "4", "5"),
]
BODY = [
    ("Раздел 1. Полевые работы",),
    ("1", "Бурение", "МНЗ 1", "100*1", 100.0),
    (None, None, "Кинф = 1", None, None),
    (None, "Примечание без обоснования", None, None, None),
    (None, "Итоги по разделу 1 Полевые работы:"),
    (None, "Итого Поз. 1-1", None, None, 100.0),
    (None, "Итого по разделу 1 Полевые работы", None, None, 100.0),
    ("Раздел 2. Камеральные работы",),
    ("2", "Обработка", "МНЗ 2", "50*1", 50.0),
    (None, "Итого по разделу 2 Камеральные работы", None, None, 50.0),
    (None, "Итоги по смете:"),
    (None, "Итоги по разделу 1 Полевые работы", None, None, 100.0),
    (None, "Итоги по разделу 2 Камеральные работы", None, None, 50.0),
    (None, "Итого", None, None, 150.0),
    (None, "ВСЕГО по смете", None, None, 150.0),
]


def _run(tmp_path, body=BODY, setup=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "смета 01.03"
    for r, row in enumerate(HEAD + body + [(None, "Руководитель проектной организации")], start=1):
        for c, v in enumerate(row, start=1):
            ws.cell(r, c).value = v
    if setup:
        setup(ws)
    wb.save(tmp_path / "in.xlsx")
    convert(str(tmp_path / "in.xlsx"), str(tmp_path / "out.xlsx"), cfg=Config())
    return openpyxl.load_workbook(tmp_path / "out.xlsx")


def _body(ws, n):
    return [tuple((str(ws.cell(r, c).value).strip() if ws.cell(r, c).value is not None else None)
                  for c in range(1, 5)) for r in range(22, 22 + n)]


def test_every_source_row_is_kept_in_order(tmp_path):
    ws = _run(tmp_path)["смета 01.03"]
    want = [tuple((list(row) + [None] * 4)[:4]) for row in BODY]
    assert _body(ws, len(BODY)) == want


def test_totals_are_live_formulas(tmp_path):
    ws = _run(tmp_path)["смета 01.03"]
    e = {str(ws.cell(r, 2).value).strip(): ws.cell(r, 5).value for r in range(22, 37)}
    assert e["Итого Поз. 1-1"] == "=SUM(E23)"
    assert e["Итого по разделу 2 Камеральные работы"] == "=SUM(E30)"
    assert e["Итоги по разделу 1 Полевые работы"] == "=E28"
    assert e["Итого"] == "=SUM(E28,E31)"
    assert e["ВСЕГО по смете"] == "=E35"


def test_unknown_total_line_keeps_source_amounts(tmp_path):
    """Строка с неизвестным смыслом: ничего не пересчитываем, итог равен исходному."""
    body = BODY[:-1] + [(None, "Непредвиденные затраты 10%", None, None, 15.0),
                        (None, "ВСЕГО по смете", None, None, 165.0)]
    ws = _run(tmp_path, body)["смета 01.03"]
    e = {str(ws.cell(r, 2).value).strip(): ws.cell(r, 5).value for r in range(22, 38)}
    assert e["Непредвиденные затраты 10%"] == 15.0
    assert e["ВСЕГО по смете"] == 165.0


def test_print_setup_is_taken_from_source(tmp_path):
    def setup(ws):
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = 8  # А3 — заведомо не как в шаблоне
        ws.page_setup.scale = 77
        ws.page_margins.left, ws.page_margins.bottom = 1.23, 0.45
        ws.print_title_rows = "9:9"
        ws.oddFooter.right.text = "Страница &P"
        ws.print_options.horizontalCentered = True
        ws.row_breaks.append(Break(id=16))

    ws = _run(tmp_path, setup=setup)["смета 01.03"]
    p = ws.page_setup
    assert (p.orientation, p.paperSize, p.scale) == ("landscape", 8, 77)
    assert (ws.page_margins.left, ws.page_margins.bottom) == pytest.approx((1.23, 0.45))
    assert ws.print_title_rows == "$21:$21"      # та же строка нумерации, со сдвигом шапки
    assert ws.oddFooter.right.text == "Страница &P"
    assert ws.print_options.horizontalCentered
    assert [b.id for b in ws.row_breaks.brk] == [28]  # после той же строки таблицы
    assert not (ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage)


@pytest.mark.parametrize("rows, moved", [(1, False), (18, True), (60, False)])
def test_signatures_are_not_split_between_pages(tmp_path, rows, moved):
    """Не влезают подписи под таблицей — на новую страницу уходит весь блок."""
    body = BODY[:2] + [(None, None, f"ПЗ {i}%;", None, 1.0) for i in range(rows)] + BODY[2:]

    def setup(ws):
        ws.page_setup.paperSize = 9
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToHeight = 0

    ws = _run(tmp_path, body, setup)["смета 01.03"]
    first = next(r for r in range(30, ws.max_row) if ws.cell(r, 1).value == "Проектная организация:")
    assert ([b.id for b in ws.row_breaks.brk] == [first - 1]) is moved
    # таблица осталась на первой странице — над одними подписями номера столбцов не нужны
    assert (ws.print_title_rows is None) is moved


def test_column_numbers_repeat_when_table_goes_on(tmp_path):
    """Таблица на нескольких страницах: номера столбцов повторяются, даже если подписи ушли отдельно."""
    def setup(ws):
        ws.page_setup.paperSize = 9
        ws.print_title_rows = "9:9"

    found = False
    for rows in range(60, 100, 4):
        body = BODY[:2] + [(None, None, f"ПЗ {i}%;", None, 1.0) for i in range(rows)] + BODY[2:]
        ws = _run(tmp_path, body, setup)["смета 01.03"]
        assert ws.print_title_rows
        found = found or bool(ws.row_breaks.brk)
    assert found


def test_amount_in_words_stays_with_the_table(tmp_path):
    """Сумма прописью на краю страницы: лист печатается чуть мельче, строка не уезжает к подписям."""
    def setup(ws):
        ws.page_setup.paperSize = 9
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToHeight = 0

    shrunk = 0
    for rows in range(12, 40):
        body = BODY[:2] + [(None, None, f"ПЗ {i}%;", None, 1.0) for i in range(rows)] + BODY[2:]
        ws = _run(tmp_path, body, setup)["смета 01.03"]
        assert ws.sheet_properties.pageSetUpPr.fitToPage  # столбец со стоимостью не отрезать
        if ws.page_margins.right > 0.75:
            shrunk += 1
            first = next(r for r in range(30, ws.max_row) if ws.cell(r, 1).value == "Проектная организация:")
            assert [b.id for b in ws.row_breaks.brk] == [first - 1]
    assert shrunk
