"""
Личная сборка: готовый публичный exe + реальные подписи, зашитые внутрь.

    python tools/make_private.py summary-estimate.exe личный.exe [--config sources/config.private.json]

Работает локально: репозиторий публичный, и сборку с реальными данными на GitHub делать нельзя.
Программа внутри та же самая, проверенная на CI, меняется только вложенный config.json.
Готовый файл отдавать лично, в Releases и в репозиторий не выкладывать.
"""
from __future__ import annotations
import argparse
import json
import os
import struct
import sys
import zlib

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from config import Config, from_dict  # noqa: E402

# формат архива PyInstaller 6 (PyInstaller/archive/writers.py, CArchiveWriter)
MAGIC = b"MEI\014\013\012\013\016"
COOKIE = "!8sIIII64s"
ENTRY = "!IIIIBc"


def replace_file(exe: bytes, name: str, data: bytes) -> bytes:
    """Заменяет вложенный файл: новые данные дописываются в конец архива, оглавление обновляется."""
    size = struct.calcsize(COOKIE)
    at = exe.rfind(MAGIC)
    if at < 0 or at + size != len(exe):
        raise ValueError("это не программа, собранная PyInstaller одним файлом")
    magic, length, toc_at, toc_len, pyver, pylib = struct.unpack(COOKIE, exe[at:])
    start = len(exe) - length
    toc = exe[start + toc_at:start + toc_at + toc_len]
    body = exe[start:start + toc_at]
    packed = zlib.compress(data, 9)
    head = struct.calcsize(ENTRY)
    out, pos, found = b"", 0, False
    while pos < len(toc):
        entry_len, *_ = struct.unpack(ENTRY, toc[pos:pos + head])
        entry = toc[pos:pos + entry_len]
        if entry[head:].rstrip(b"\0").decode("utf-8") == name:
            kind = entry[head - 1:head]
            entry = struct.pack(ENTRY, entry_len, len(body), len(packed), len(data), 1, kind) + entry[head:]
            found = True
        out += entry
        pos += entry_len
    if not found:
        raise ValueError(f"в программе нет {name}")
    body += packed
    cookie = struct.pack(COOKIE, magic, len(body) + len(out) + size, len(body), len(out), pyver, pylib)
    return exe[:start] + body + out + cookie


def main() -> int:
    ap = argparse.ArgumentParser(description="Зашить реальные подписи в готовый exe")
    ap.add_argument("source")
    ap.add_argument("target")
    ap.add_argument("--config", default=os.path.join(ROOT, "sources", "config.private.json"))
    a = ap.parse_args()
    with open(a.config, encoding="utf-8") as f:
        values = json.load(f)
    cfg, stub = from_dict(values), Config()
    left = [k for k in ("org_short", "org_dir_name", "gip_name", "cust_dir_name")
            if getattr(cfg, k) == getattr(stub, k)]
    if left:
        print("Остались заглушки:", ", ".join(left))
        return 1
    with open(a.source, "rb") as f:
        exe = f.read()
    exe = replace_file(exe, "config.json", json.dumps(values, ensure_ascii=False).encode("utf-8"))
    with open(a.target, "wb") as f:
        f.write(exe)
    print("Готово:", a.target)
    return 0


if __name__ == "__main__":
    sys.exit(main())
