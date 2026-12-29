"""
Логика окна без интерфейса: разбор выгрузок для просмотра, сохранение настроек,
конвертация с понятными ошибками. Здесь нет Qt, поэтому всё проверяется обычными тестами.
"""
from __future__ import annotations
import dataclasses
import json
import os
import sys
from dataclasses import dataclass, field

from config import Config, from_dict, load_config, to_dict
from render import convert, convert_batch, default_report_name
from smeta_parser import Smeta, parse_workbook

_TOL = 0.001  # тыс. руб.


@dataclass
class FilePreview:
    """Что программа нашла в выгрузке — показывается до конвертации."""
    path: str
    smetas: list[Smeta] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    error: str | None = None

    @property
    def name(self) -> str:
        return os.path.basename(self.path)

    @property
    def total(self) -> float:
        return sum(s.subtotal_no_vat or 0.0 for s in self.smetas)

    @property
    def has_izyskaniya(self) -> bool:
        return any(s.suffix == "03" for s in self.smetas)


def friendly_error(ex: Exception) -> str:
    if isinstance(ex, PermissionError):
        return "Файл открыт в Excel или защищён от записи. Закройте его и повторите."
    if isinstance(ex, FileNotFoundError):
        return "Файл не найден: возможно, его переместили или удалили."
    if type(ex).__name__ in ("BadZipFile", "InvalidFileException"):
        return "Это не файл Excel .xlsx. Сохраните выгрузку в формате .xlsx."
    return str(ex) or type(ex).__name__


def inspect_file(path: str) -> FilePreview:
    pv = FilePreview(path)
    skipped: list[str] = []
    try:
        pv.smetas = parse_workbook(path, skipped)
    except Exception as ex:  # noqa: BLE001 — показать в окне, а не упасть
        pv.error = friendly_error(ex)
        return pv
    if not pv.smetas:
        pv.error = "В файле нет листов со сметами (не найдена таблица с колонкой «№ пп»)."
        return pv
    if skipped:
        pv.warnings.append("Пропущены листы без таблицы сметы: " + ", ".join(skipped))
    for sm in pv.smetas:
        items = sum(it.total or 0.0 for sec in sm.sections for it in sec.items)
        # в изысканиях коэффициент начисляется на раздел, тогда сходиться должны итоги разделов
        by_section = sum(max((t.value or 0.0 for t in sec.totals), default=0.0) for sec in sm.sections)
        if sm.subtotal_no_vat is None:
            pv.warnings.append(f"Смета №{sm.number}: в файле нет строки «Итого»")
        elif min(abs(items - sm.subtotal_no_vat), abs(by_section - sm.subtotal_no_vat)) > _TOL:
            pv.warnings.append(
                f"Смета №{sm.number}: сумма позиций {money(items)} не равна итогу {money(sm.subtotal_no_vat)}. "
                "В комплекте останется итог из файла")
    return pv


def money(v: float | None) -> str:
    """1234.5 -> '1 234,50000' (тыс. руб., как в сметах)."""
    return "—" if v is None else f"{v:,.5f}".replace(",", "\u00a0").replace(".", ",")


def short_kind(kind: str) -> str:
    """«Проектные работы (рабочая документация). Подготовка …» -> «Рабочая документация, …»."""
    s = kind.strip()
    if s.lower().startswith("проектные работы (") and ")" in s:
        head, tail = s[len("проектные работы ("):].split(")", 1)
        tail = tail.strip(" .,").replace("Подготовка информационной модели", "БИМ")
        s = head + (f", {tail}" if tail else "")
        s = s[:1].upper() + s[1:]
    return s or "Вид работ не указан"


def suggest_output(pv: FilePreview) -> str:
    """Рядом с исходником, с именем по содержимому."""
    return os.path.join(os.path.dirname(pv.path), default_report_name(pv.smetas))


# ---------- настройки пользователя ----------

def settings_path() -> str:
    if sys.platform.startswith("win"):
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
    elif sys.platform == "darwin":
        base = os.path.expanduser("~/Library/Application Support")
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or os.path.expanduser("~/.config")
    return os.path.join(base, "summary-estimate", "settings.json")


def load_settings(defaults: Config, path: str | None = None) -> Config:
    """Сохранённые реквизиты поверх вложенных. Битый файл не мешает запуску."""
    try:
        with open(path or settings_path(), encoding="utf-8") as f:
            saved = json.load(f)
        # заглушки, сохранённые публичной сборкой, не должны перекрывать подписи, зашитые в личную
        stub = to_dict(Config())
        saved = {k: v for k, v in saved.items() if v != stub.get(k)}
        return from_dict({**to_dict(defaults), **saved})
    except (OSError, ValueError, TypeError, AttributeError):
        return defaults


def save_settings(cfg: Config, path: str | None = None) -> None:
    """Запоминаем подписантов и НДС; суммы и объёмы у каждого проекта свои."""
    keep = ("org_short", "org_dir_title1", "org_dir_title2", "org_dir_name", "gip_name",
            "cust_dir_title", "cust_dir_title2", "cust_dir_name", "vat_rate")
    path = path or settings_path()
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({k: v for k, v in dataclasses.asdict(cfg).items() if k in keep},
                      f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    except OSError:
        pass  # не смогли запомнить — конвертации это не мешает


def bundled_config(resource_dir: str) -> Config:
    """config.json рядом с программой, иначе вложенный в неё."""
    for d in (os.path.dirname(os.path.abspath(sys.executable)), resource_dir):
        p = os.path.join(d, "config.json")
        if os.path.exists(p):
            return load_config(p)
    return Config()


# ---------- конвертация ----------

@dataclass
class RunResult:
    done: list[str]        # готовые файлы
    errors: list[str]      # понятные сообщения


def run(previews: list[FilePreview], target: str, donor: str, cfg: Config) -> RunResult:
    """Один файл -> target это файл; несколько -> target это папка."""
    if len(previews) == 1:
        pv = previews[0]
        if os.path.exists(target) and os.path.samefile(pv.path, target):
            return RunResult([], ["Нельзя сохранить комплект поверх исходной выгрузки. Выберите другое имя."])
        try:
            convert(pv.path, target, donor, cfg)
            return RunResult([target], [])
        except Exception as ex:  # noqa: BLE001
            return RunResult([], [friendly_error(ex)])
    res = convert_batch([p.path for p in previews], target, donor, cfg)
    return RunResult([r["output"] for r in res if not r["error"]],
                     [f"{os.path.basename(r['input'])}: {r['error']}" for r in res if r["error"]])
