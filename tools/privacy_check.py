"""
Граница приватности: репозиторий публичный, поэтому наружу уходят только заглушки.

    python tools/privacy_check.py                 # файлы репозитория
    python tools/privacy_check.py --push          # + всё, что уйдёт на GitHub (запускать перед push)
    python tools/privacy_check.py --build dist    # готовая программа (exe / .app), запускает CI

Что проверяется:
  * таблицы, документы, архивы, фото и видео — только из списка ALLOWED;
  * config.json совпадает с заглушками из config.py;
  * в template.xlsx нет текстов, а в свойствах таблиц — имён авторов;
  * в текстах, именах файлов и сообщениях коммитов нет слов из sources/private_words.txt
    (локальный список реальных имён, в git не попадает; на CI его нет — там этот пункт пропускается);
  * история продолжает origin/master, почта автора новых коммитов — noreply.

Найденные слова не печатаются: вывод CI тоже публичный.
"""
from __future__ import annotations
import argparse
import dataclasses
import io
import json
import os
import re
import subprocess
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from config import Config, from_dict  # noqa: E402

ALLOWED = {"template.xlsx", "examples/demo_raw.xlsx", "app.ico", "app.icns", "app_icon.png"}
RISKY = re.compile(r"\.(xls[xmb]?|docx?|pdf|csv|zip|7z|rar|png|jpe?g|heic|ic[on]s?|mp4|mov|env|pem|key)$", re.I)
NEUTRAL_AUTHORS = {"", "summary-estimate", "summary-estimate demo", "openpyxl"}
WORDS_FILE = os.path.join(ROOT, "sources", "private_words.txt")


def git(*args: str) -> bytes:
    return subprocess.run(["git", "-c", "core.quotepath=off", *args], cwd=ROOT,
                          check=True, capture_output=True).stdout


def load_words(path: str = WORDS_FILE) -> list[str]:
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        return [w.strip().lower() for w in f if w.strip() and not w.startswith("#")]


def check_config(data: bytes, where: str) -> list[str]:
    cfg = from_dict(json.loads(data.decode("utf-8-sig")))
    bad = [k for k, v in dataclasses.asdict(Config()).items()
           if dataclasses.asdict(cfg)[k] != v and k != "vat_rate"]
    return [f"{where}: не заглушки в полях {', '.join(bad)}"] if bad else []


def check_xlsx(data: bytes, where: str, is_template: bool) -> list[str]:
    out = []
    z = zipfile.ZipFile(io.BytesIO(data))
    props = "".join(z.read(n).decode("utf-8", "replace") for n in z.namelist() if n.startswith("docProps/"))
    people = re.findall(r"<(?:dc:creator|cp:lastModifiedBy|Manager|Company)>([^<]*)", props)
    if any(p.strip() not in NEUTRAL_AUTHORS for p in people):
        out.append(f"{where}: в свойствах файла есть имя автора или организации")
    if any("externalLink" in n or "comments" in n.lower() for n in z.namelist()):
        out.append(f"{where}: есть внешние ссылки или примечания")
    if is_template:
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(data))
        texts = [c.coordinate for ws in wb for row in ws.iter_rows() for c in row
                 if c.value is not None and not str(c.value).startswith("=")]
        if texts:
            out.append(f"{where}: в шаблоне остались данные ({len(texts)} ячеек)")
    return out


def has_words(data: bytes, words: list[str]) -> bool:
    if data[:2] == b"PK":  # xlsx: смотрим распакованное содержимое
        z = zipfile.ZipFile(io.BytesIO(data))
        data = b"\n".join(z.read(n) for n in z.namelist())
    text = data.decode("utf-8", "ignore").lower()
    return any(w in text for w in words)


def check_file(name: str, data: bytes, words: list[str]) -> list[str]:
    out = []
    if RISKY.search(name) and name not in ALLOWED:
        out.append(f"{name}: таких файлов в публичном репозитории быть не должно")
    if name == "config.json":
        out += check_config(data, name)
    if name.endswith(".xlsx") and name in ALLOWED:
        out += check_xlsx(data, name, name == "template.xlsx")
    if has_words(name.encode() + b"\n" + data, words):
        out.append(f"{name}: есть слово из списка приватных")
    return out


def check_tree(words: list[str]) -> list[str]:
    out = []
    for name in git("ls-files", "-z").decode().split("\0"):
        path = os.path.join(ROOT, name)
        if name and os.path.islink(path):
            out.append(f"{name}: ссылка на файл вне репозитория")
        elif name and os.path.isfile(path):
            with open(path, "rb") as f:
                out += check_file(name, f.read(), words)
    return out


def check_push(words: list[str]) -> list[str]:
    """Каждая версия каждого файла в новых коммитах: удалённое позже тоже остаётся в истории."""
    if not words:
        return [f"нет списка приватных слов: {os.path.relpath(WORDS_FILE, ROOT)}"]
    if subprocess.run(["git", "merge-base", "--is-ancestor", "origin/master", "HEAD"], cwd=ROOT).returncode:
        return ["эта история не продолжает origin/master (старая локальная ветка?) — пушить нельзя"]
    out = []
    for commit in git("rev-list", "origin/master..HEAD").decode().split():
        author, committer = git("show", "-s", "--format=%ae%n%ce", commit).decode().split()
        if not all(e.endswith("@users.noreply.github.com") for e in (author, committer)):
            out.append(f"{commit[:7]}: в авторе коммита настоящая почта")
        if has_words(git("show", "-s", "--format=%an%n%cn%n%B", commit), words):
            out.append(f"{commit[:7]}: приватное слово в сообщении коммита")
        names = git("diff-tree", "-r", "-z", "--root", "--no-commit-id", "--name-only",
                    "--diff-filter=d", commit).decode().split("\0")
        for name in filter(None, names):
            out += [f"{commit[:7]} {e}" for e in check_file(name, git("show", f"{commit}:{name}"), words)]
    return out


def built_files(path: str) -> dict[str, bytes]:
    """Данные, вложенные в готовую программу: {имя: содержимое}."""
    if os.path.isdir(path):
        found = {}
        for base, _dirs, names in os.walk(path):
            for n in names:
                full = os.path.join(base, n)
                if os.path.islink(full):
                    continue
                if n.endswith(".exe"):
                    found.update(built_files(full))
                elif n in ("config.json", "template.xlsx") or re.search(r"\.(xlsx|json)$", n):
                    with open(full, "rb") as f:
                        found[n] = f.read()
        return found
    from PyInstaller.archive.readers import CArchiveReader
    arc = CArchiveReader(path)
    return {n: arc.extract(n) for n in arc.toc if re.search(r"\.(xlsx|json)$", n)}


def check_build(path: str, words: list[str]) -> list[str]:
    files = built_files(path)
    out = [f"в программе нет {n}" for n in ("config.json", "template.xlsx") if n not in files]
    for name, data in files.items():
        if name not in ("config.json", "template.xlsx"):
            out.append(f"лишний файл в программе: {name}")
        else:
            out += check_file(name, data, words)
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description="Проверка, что наружу не уходят реальные данные")
    ap.add_argument("--push", action="store_true", help="проверить и новые коммиты")
    ap.add_argument("--build", metavar="ПУТЬ", help="проверить готовую программу (файл или папку)")
    args = ap.parse_args()
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(encoding="utf-8")
    words = load_words()
    problems = check_build(args.build, words) if args.build else check_tree(words)
    if args.push:
        problems += check_push(words)
    for p in problems:
        print("НЕЛЬЗЯ:", p)
    if not problems:
        print("Приватность: чисто" + ("" if words else " (без списка имён)"))
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
