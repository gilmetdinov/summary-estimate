"""Проверка приватности ловит то, ради чего написана."""
from __future__ import annotations

import io
import json

import openpyxl

from tools import privacy_check as pc


def xlsx(creator="summary-estimate", cell=None) -> bytes:
    wb = openpyxl.Workbook()
    wb.properties.creator = creator
    wb.active["A1"] = cell
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_repository_is_clean():
    assert pc.check_tree(pc.load_words()) == []


def test_real_signers_in_config_are_caught():
    assert pc.check_file("config.json", json.dumps({"gip_name": "А.А. Тестов"}).encode(), [])


def test_template_with_author_or_data_is_caught():
    assert pc.check_file("template.xlsx", xlsx(), []) == []
    assert pc.check_file("template.xlsx", xlsx(creator="Тестов А.А."), [])
    assert pc.check_file("template.xlsx", xlsx(cell="ООО «Тест»"), [])


def test_foreign_spreadsheet_and_private_word_are_caught():
    assert pc.check_file("смета.xlsx", xlsx(), [])
    found = pc.check_file("README.md", "Заказчик: Тестовэнерго".encode(), ["тестовэнерго"])
    assert found and "тестовэнерго" not in found[0].lower()  # само слово в лог не попадает
