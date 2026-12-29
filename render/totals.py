"""
Строки итогов сметы: переносятся из выгрузки все, в том же порядке и с теми же подписями.

Числа — живые формулы. Если формула не сходится со значением выгрузки (в смете есть
итоговая строка, смысл которой программа не знает), ставится число из выгрузки:
сумма в бланке всегда равна исходной.
"""
from __future__ import annotations
import re

from smeta_parser import Smeta, TotalLine, _SUBTOTAL, _VAT
from config import Config
from render.donor import Donor
from render.style import put

_SECTION_SUM = re.compile(r"^\s*Итог\w*\s+по\s+разделу\s*(\d+)?", re.IGNORECASE)
_GRAND = re.compile(r"^\s*ВСЕГО\s+по\s+смете", re.IGNORECASE)
_TOL = 0.001  # тыс. руб.: расхождение на округлениях


def _close(a, b) -> bool:
    return b is None or abs(a - b) <= _TOL


def _put_line(ws, R: int, S, label: str, value, row: int, height=15.0):
    """Строка итогов; row — строка донора, с которой берётся оформление."""
    put(ws, R, 1, None, S[f"A{row}"])
    put(ws, R, 2, label, S[f"B{row}"], c2=3, height=height)
    put(ws, R, 4, None, S[f"D{row}"])
    put(ws, R, 5, value, S["E51" if row == 50 else f"E{row}"], height=height)


def section_sum(items: list, rows: list[int]) -> tuple[str | None, float]:
    """(формула суммы позиций раздела, её значение по данным выгрузки)."""
    formula = "=SUM(" + ",".join(f"E{r}" for r in rows) + ")" if rows else None
    return formula, sum(it.total or 0.0 for it in items)


def render_section_totals(ws, R: int, d: Donor, totals: list[TotalLine],
                          formula: str | None, value: float) -> tuple[int, str | None, float]:
    """Итоги раздела. Возвращает (следующая строка, адрес итога раздела, его значение).

    В изысканиях итог раздела больше суммы позиций (коэффициент на раздел целиком) —
    тогда остаётся число из выгрузки, и дальше по цепочке идёт оно.
    """
    addr, total = None, value
    for t in totals:
        if t.value is None:
            _put_line(ws, R, d.sm, t.label, None, 50)
        else:
            known = bool(_SECTION_SUM.match(t.label) or _SUBTOTAL.match(t.label))
            cell = formula if known and formula and _close(value, t.value) else t.value
            bold = bool(_SECTION_SUM.match(t.label))
            _put_line(ws, R, d.sm, t.label if bold else f"     {t.label}", cell, 49 if bold else 51)
            if bold or addr is None:
                addr, total = f"E{R}", t.value
        R += 1
    return R, addr, total


def render_smeta_totals(ws, R: int, d: Donor, sm: Smeta, cfg: Config,
                        sections: list[tuple[str, float]]) -> tuple[int, str, str]:
    """Итоги по смете. sections — [(адрес или выражение итога раздела, значение)].

    Возвращает (следующая строка, адрес суммы без НДС, адрес ВСЕГО).
    """
    S = d.sm
    all_sum = "=SUM(" + ",".join(a for a, _ in sections) + ")" if sections else None
    all_value = sum(v for _, v in sections)
    lines = sm.totals or [TotalLine("Итоги по смете:", None),
                          TotalLine("Итого", None), TotalLine("ВСЕГО по смете", None)]
    subtotal = grand = vat = None
    for t in lines:
        label = f"     {t.label}"
        if _SUBTOTAL.match(t.label):
            ok = all_sum and _close(all_value, t.value)
            _put_line(ws, R, S, label, all_sum if ok else t.value, 51)
            subtotal = f"E{R}"
        elif _VAT.match(t.label):
            subtotal = subtotal or (all_sum or "=0").lstrip("=")
            _put_line(ws, R, S, f"     НДС {cfg.vat_pct}%", f"=ROUND({subtotal}*{cfg.vat_rate},5)", 52)
            vat = f"E{R}"
        elif _GRAND.match(t.label):
            subtotal = subtotal or (all_sum or "=0").lstrip("=")
            base = sm.subtotal_no_vat if sm.subtotal_no_vat is not None else all_value
            ok = _close(base + (sm.vat or 0.0), t.value)
            formula = f"={subtotal}" + (f"+{vat}" if vat else "")
            _put_line(ws, R, S, label, formula if ok else t.value, 53)
            grand = f"E{R}"
        elif t.value is None:
            _put_line(ws, R, S, t.label, None, 50)
        else:
            m = _SECTION_SUM.match(t.label)
            i = int(m.group(1)) - 1 if m and m.group(1) else -1
            ok = 0 <= i < len(sections) and _close(sections[i][1], t.value)
            _put_line(ws, R, S, label, f"={sections[i][0]}" if ok else t.value, 51)
        R += 1
    grand = grand or subtotal or f"E{R - 1}"
    if subtotal is None or not subtotal.startswith("E"):
        subtotal = grand
    return R, subtotal, grand
