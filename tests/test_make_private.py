"""Личная сборка: подмена config.json внутри архива PyInstaller."""
from __future__ import annotations

import json

import pytest

from tools.make_private import replace_file


def test_replaces_only_requested_file(tmp_path):
    writers = pytest.importorskip("PyInstaller.archive.writers")
    from PyInstaller.archive.readers import CArchiveReader
    entries = []
    for name, text in (("config.json", '{"gip_name": "заглушка"}'), ("template.xlsx", "шаблон")):
        p = tmp_path / name
        p.write_text(text, encoding="utf-8")
        entries.append((name, str(p), True, "x"))
    pkg = tmp_path / "app.pkg"
    writers.CArchiveWriter(str(pkg), entries, "python312.dll")
    new = json.dumps({"gip_name": "А.А. Тестов"}, ensure_ascii=False).encode()
    exe = tmp_path / "app.exe"
    exe.write_bytes(replace_file(b"MZ-loader" + pkg.read_bytes(), "config.json", new))
    arc = CArchiveReader(str(exe))
    assert arc.extract("config.json") == new
    assert arc.extract("template.xlsx") == "шаблон".encode()


def test_rejects_foreign_file():
    with pytest.raises(ValueError):
        replace_file(b"MZ" + b"\0" * 200, "config.json", b"{}")
