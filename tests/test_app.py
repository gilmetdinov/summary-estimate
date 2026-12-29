"""Окно программы и его логика. Qt запускается без экрана."""
from __future__ import annotations

import os
import subprocess
import sys
import time

import openpyxl
import pytest

import app_core as core
from config import Config

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


# --- логика без Qt ---

def test_inspect_reports_unreadable_file(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_text("это не excel")
    assert "не файл Excel" in core.inspect_file(str(p)).error


def test_inspect_warns_when_total_does_not_match(raw_xlsx):
    pv = core.inspect_file(raw_xlsx)  # позиции 150,5, а «Итого» 163
    assert pv.error is None and pv.total == pytest.approx(163.0)
    assert any("не равна итогу" in w for w in pv.warnings)


def test_settings_roundtrip_keeps_signers_only(tmp_path):
    path = str(tmp_path / "dir" / "settings.json")
    core.save_settings(Config(org_dir_name="А.А. Тестов", vat_rate=0.2, unit_cost_proj=5.0), path)
    got = core.load_settings(Config(), path)
    assert (got.org_dir_name, got.vat_rate, got.unit_cost_proj) == ("А.А. Тестов", 0.2, None)


def test_saved_stubs_do_not_hide_built_in_signers(tmp_path):
    path = str(tmp_path / "s.json")
    core.save_settings(Config(gip_name="Б.Б. Правка"), path)  # остальное — заглушки
    got = core.load_settings(Config(org_dir_name="А.А. Тестов", gip_name="В.В. Тестов"), path)
    assert (got.org_dir_name, got.gip_name) == ("А.А. Тестов", "Б.Б. Правка")


@pytest.mark.parametrize("text", ["{битый", "[]", "null"])
def test_broken_settings_do_not_break_start(tmp_path, text):
    p = tmp_path / "s.json"
    p.write_text(text, encoding="utf-8")
    assert core.load_settings(Config(), str(p)) == Config()


def test_run_refuses_to_overwrite_source(raw_xlsx):
    before = open(raw_xlsx, "rb").read()
    res = core.run([core.inspect_file(raw_xlsx)], raw_xlsx, "template.xlsx", Config())
    assert res.errors and open(raw_xlsx, "rb").read() == before


@pytest.mark.parametrize("kind, short", [
    ("Проектные работы (рабочая документация)", "Рабочая документация"),
    ("Проектные работы (проектная документация). Подготовка информационной модели",
     "Проектная документация, БИМ"),
    ("Инженерно-геодезические изыскания", "Инженерно-геодезические изыскания"),
    ("", "Вид работ не указан")])
def test_short_kind(kind, short):
    assert core.short_kind(kind) == short


# --- окно ---

@pytest.fixture
def window(tmp_path):
    pytest.importorskip("PySide6")
    import app
    qt = app.make_app([])
    w = app.MainWindow(Config(), str(tmp_path / "settings.json"))
    w.show()
    yield w, qt
    w.close()


def test_button_needs_readable_file(window, raw_xlsx, tmp_path):
    w, _ = window
    assert not w.go.isEnabled()
    bad = tmp_path / "bad.xlsx"
    bad.write_text("x")
    w.add_files([str(bad)])
    assert not w.go.isEnabled() and w.warn.isVisible()
    w.add_files([raw_xlsx, raw_xlsx])  # повтор не добавляется
    assert len(w.files) == 2 and w.go.isEnabled()


def test_window_builds_kit_with_form_values(window, raw_xlsx, tmp_path):
    w, qt = window
    w.add_files([raw_xlsx])
    w.edits["org_dir_name"].setText("А.А. Тестов")
    w.gosexp.setChecked(True)
    w.edits["gosexp_value"].setText("1 234,5")
    out = str(tmp_path / "kit.xlsx")
    w.start(w.ready(), out)
    end = time.time() + 20
    while w.busy and time.time() < end:
        qt.processEvents()
        time.sleep(0.01)
    assert w.result_paths == [out] and w.open_file.isVisible()
    values = [c.value for row in openpyxl.load_workbook(out)["св.смета"].iter_rows() for c in row]
    assert "А.А. Тестов" in values and 1234.5 in values
    assert core.load_settings(Config(), w.settings_path).org_dir_name == "А.А. Тестов"


def test_self_test_mode(raw_xlsx, tmp_path):
    app = pytest.importorskip("app")
    out = tmp_path / "kit.xlsx"
    assert app.self_test(raw_xlsx, str(out)) == 0 and out.exists()
    assert app.self_test(str(tmp_path / "нет.xlsx"), str(out)) == 1


def test_russian_messages_do_not_break_narrow_console(tmp_path):
    """Нерусская Windows: консоль в cp1252, а программа пишет о пропущенном листе по-русски."""
    pytest.importorskip("PySide6")
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    wb = openpyxl.load_workbook(os.path.join(root, "examples", "demo_raw.xlsx"))
    wb.create_sheet("св.смета")
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    r = subprocess.run([sys.executable, os.path.join(root, "app.py"), "--self-test", str(src), str(out)],
                       env={**os.environ, "PYTHONIOENCODING": "cp1252", "PYTHONUTF8": "0"},
                       capture_output=True, timeout=60)
    assert r.returncode == 0 and out.exists(), r.stderr


def test_text_in_number_field_is_reported(window, raw_xlsx):
    w, _ = window
    w.add_files([raw_xlsx])
    w.edits["vat_pct"].setText("двадцать")
    w.on_convert()
    assert "нужно число" in w.result_text.text() and not w.busy
