"""Замечания сметчицы к первой сборке: каждое закрыто отдельным тестом (данные вымышленные)."""
from __future__ import annotations

import openpyxl
import pytest

from config import Config, Placeholder
from render import convert

OBJ = "Капитальный ремонт условной тепловой сети от точки А до точки Б в городе N"
PD = "Проектные работы (проектная документация)"
RD = "Проектные работы (рабочая документация)"
BIM = ". Подготовка информационной модели"


def _sheet(wb, number, kind, vat):
    ws = wb.create_sheet(f"смета {number}")
    rows = [
        (f"СМЕТА № {number}",), ("на проектные работы",), (f"{OBJ}, {kind}",),
        ("Заказчик",), (None, "АО «Заказчик»"),
        ("Проектная организация",), (None, "ООО «Проект»"),
        ("№ пп", "Наименование", "Обоснование", "Расчет", "Стоимость"),
        ("1", "2", "3", "4", "5"),
        ("Раздел 1. Документация",),
        ("1", "Работа «первая»", "МНЗ", "100*1", 100.0),
        (None, None, "ПЗ", None, 100.0),
        (None, "Итоги по смете:"),
        (None, "     Итого Поз. 1-1", None, None, 100.0),
    ]
    if vat:
        rows += [(None, "     НДС 22%", None, None, 22.0)]
    rows += [(None, "     ВСЕГО по смете", None, None, 122.0 if vat else 100.0)]
    for r, row in enumerate(rows, start=1):
        for c, v in enumerate(row, start=1):
            ws.cell(r, c).value = v


@pytest.fixture
def build(tmp_path):
    def _build(items, cfg=None, vat=True):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for number, kind in items:
            _sheet(wb, number, kind, vat)
        src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
        wb.save(src)
        convert(str(src), str(out), cfg=cfg or Config())
        return openpyxl.load_workbook(out)
    return _build


def _texts(ws):
    return [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]


FOUR = [("12.01.01", PD), ("12.01.02", PD + BIM), ("12.02.01", RD), ("12.02.02", RD + BIM)]


def test_kind_comes_from_smeta_text(build):
    ws = build(FOUR)["св.смета"]
    assert [ws[f"B{r}"].value for r in range(20, 24)] == [k for _, k in FOUR]


def test_appendix_numbers_are_unique(build):
    wb = build(FOUR)
    got = [wb[f"смета {n}"]["E1"].value for n, _ in FOUR]
    assert got == [f'=CONCATENATE("Приложение №3.",F1,".","{x}")' for x in ("1.1", "1.2", "2.1", "2.2")]


@pytest.mark.parametrize("vat", [True, False])
def test_vat_row_only_if_in_source(build, vat):
    cfg = Config(izyskaniya=Placeholder("Инженерно-геодезические изыскания"))
    wb = build([("01.01", PD)], cfg, vat=vat)
    for title in ("смета 01.01", "изыскания_01"):
        texts = _texts(wb[title])
        assert any(t.strip().startswith("НДС") for t in texts) is vat
        propis = next(t for t in texts if "Всего по смете" in t)
        assert ("Всего по смете с НДС" in propis) is vat
        assert ("Всего по смете без НДС" in propis) is not vat
    # в сводной НДС считается всегда
    assert "НДС 22%" in _texts(wb["св.смета"])


def test_gosexpertiza_goes_to_total_column(build):
    cfg = Config(gosexpertiza=Placeholder("Государственная экспертиза", "", 50.0, "proj"))
    ws = build([("01.01", PD)], cfg)["св.смета"]
    assert ws["E21"].value is None and ws["F21"].value is None
    assert ws["G21"].value == 50.0
    assert ws["P21"].value == '=IFERROR(G21/O21*1000,"")'
    assert ws["H19"].value == "=G19-G21"


def test_gosexpertiza_without_value_keeps_formula(build):
    cfg = Config(gosexpertiza=Placeholder("Государственная экспертиза", "", None, "proj"))
    ws = build([("01.01", PD)], cfg)["св.смета"]
    assert ws["F21"].value is None and ws["G21"].value == "=SUM(E21:F21)"


@pytest.mark.parametrize("osn, expected", [
    ("Смета №", "Смета №01.03"), ("", "Смета №01.03"), ("НЗ_ИГДИ", "Смета №01.03"),
    ("Договор 5", "Договор 5")])
def test_izyskaniya_row(build, osn, expected):
    cfg = Config(izyskaniya=Placeholder("Инженерно-геодезические изыскания", osn))
    wb = build([("01.01", PD)], cfg)
    ws, iz = wb["св.смета"], wb["изыскания_01"]
    assert ws["D21"].value == expected
    addr = ws["E21"].value.split("!")[1]
    assert ws["E21"].value.startswith("='изыскания_01'!") and str(iz[addr].value).startswith("=SUM(")
    assert iz["A8"].value == f"{OBJ}. Инженерно-геодезические изыскания"
    assert iz["B12"].value == 'АО "Заказчик"'


def test_straight_quotes_everywhere(build):
    cfg = Config(izyskaniya=Placeholder("Изыскания «а»"), gosexpertiza=Placeholder("Экспертиза «б»"))
    for ws in build([("01.01", PD)], cfg):
        assert not [t for t in _texts(ws) if "«" in t or "»" in t], ws.title


def test_tables_have_no_border_gaps(build):
    cfg = Config(izyskaniya=Placeholder("Изыскания"))
    wb = build([("01.01", PD)], cfg)
    ws = wb["св.смета"]
    for r in range(19, 25):
        for c in range(4, 8):
            b = ws.cell(r, c).border
            assert all(s.style for s in (b.right, b.top, b.bottom)), (r, c)
    iz = wb["изыскания_01"]
    for r in range(22, 31):
        assert iz.cell(r, 1).border.left.style and iz.cell(r, 5).border.right.style, r


def test_header_lines_do_not_wrap(build):
    wb = build([("01.01", PD)], Config(izyskaniya=Placeholder("Изыскания")))
    for title, col in (("св.смета", "G"), ("смета 01.01", "E"), ("изыскания_01", "E")):
        for r in (2, 3, 4):
            assert not wb[title][f"{col}{r}"].alignment.wrap_text, (title, r)
