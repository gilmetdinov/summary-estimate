"""
Окно конвертера смет ПИР (Qt / PySide6).

Сметчица: перетащить выгрузки Гранд Сметы в окно -> увидеть, какие сметы и суммы найдены
-> «Собрать комплект» -> открыть готовый файл. Реквизиты вводятся один раз и запоминаются.

Здесь только интерфейс; разбор, настройки и конвертация — в app_core.py, config.py, render/.
"""
from __future__ import annotations
import os
import sys
import threading

# В «оконном» exe sys.stdout/stderr = None, и любой print() падает. Подменяем до импортов.
for _name in ("stdout", "stderr"):
    if getattr(sys, _name, None) is None:
        setattr(sys, _name, open(os.devnull, "w", encoding="utf-8"))
    elif hasattr(getattr(sys, _name), "reconfigure"):  # русский текст на нерусской Windows
        getattr(sys, _name).reconfigure(errors="replace")

from PySide6.QtCore import QLibraryInfo, Qt, QTranslator, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QFont, QIcon, QPalette
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QHeaderView, QLabel,
    QLineEdit, QMainWindow, QMessageBox, QPushButton, QScrollArea, QStackedWidget,
    QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget,
)

import app_core as core
from config import Config, config_from_strings
from version import __version__

APP_TITLE = "Конвертер смет ПИР"
RES = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
DONOR_PATH = os.path.join(RES, "template.xlsx")

IZYSK_NAME = "Инженерно-геодезические изыскания"
GOSEXP_NAME = ("Государственная экспертиза проектной документации в части проверки "
               "достоверности определения сметной стоимости")

STYLE = """
QWidget { color: #1b2330; }
QMainWindow, #root { background: #f3f5f9; }
#panel, #drop, #result { background: #ffffff; border: 1px solid #dbe1ea; border-radius: 10px; }
#drop { border: 2px dashed #a9b8d0; }
#drop[over="true"] { border-color: #2459d6; background: #eef3ff; }
#h1 { font-size: 17pt; font-weight: 600; }
#h2 { font-size: 12pt; font-weight: 600; }
#hint { color: #5a6679; }
#warn { background: #fff6e0; border: 1px solid #f0d48a; border-radius: 8px; padding: 8px 10px; color: #6b4a00; }
#result[bad="true"] { background: #fff1f0; border-color: #eeb4ae; }
#result[bad="false"] { background: #effaf3; border-color: #a9dcbb; }
QLineEdit { background: #ffffff; border: 1px solid #c5cedb; border-radius: 6px; padding: 6px 8px;
            selection-background-color: #2459d6; }
QLineEdit:focus { border: 1px solid #2459d6; }
QPushButton { background: #ffffff; border: 1px solid #c5cedb; border-radius: 6px; padding: 7px 14px; }
QPushButton:hover { background: #f0f4fb; }
QPushButton:focus { border-color: #2459d6; }
QPushButton:disabled { color: #98a2b3; background: #f3f5f9; }
QPushButton#primary { background: #2459d6; border-color: #2459d6; color: #ffffff; font-weight: 600;
                      padding: 11px 26px; font-size: 11pt; }
QPushButton#primary:hover { background: #1c49b4; }
QPushButton#primary:focus { border: 2px solid #0f2f7d; padding: 10px 25px; }
QPushButton#primary:disabled { background: #b9c6e2; border-color: #b9c6e2; }
QTreeWidget { background: #ffffff; border: none; }
QTreeWidget::item { padding: 5px 2px; }
QTreeWidget::item:selected { background: #e6edfd; color: #1b2330; }
QHeaderView::section { background: #ffffff; border: none; border-bottom: 1px solid #dbe1ea;
                       padding: 6px 4px; color: #5a6679; }
QScrollArea { border: none; background: transparent; }
#side { background: transparent; }
"""


def label(text: str, name: str = "", wrap: bool = False) -> QLabel:
    w = QLabel(text)
    w.setObjectName(name)
    w.setWordWrap(wrap)
    return w


def restyle(w: QWidget, prop: str, value) -> None:
    w.setProperty(prop, value)
    w.style().unpolish(w)
    w.style().polish(w)


class DropArea(QFrame):
    """Пустое состояние: сюда перетаскивают выгрузки, пока файлов нет."""

    def __init__(self, on_pick):
        super().__init__(objectName="drop")
        lay = QVBoxLayout(self)
        lay.addStretch()
        lay.addWidget(label("Перетащите сюда выгрузки из Гранд Сметы", "h2"), alignment=Qt.AlignCenter)
        lay.addWidget(label("Файлы .xlsx, можно несколько сразу", "hint"), alignment=Qt.AlignCenter)
        lay.addSpacing(10)
        btn = QPushButton("Выбрать файлы…")
        btn.clicked.connect(on_pick)
        lay.addWidget(btn, alignment=Qt.AlignCenter)
        lay.addStretch()


class MainWindow(QMainWindow):
    finished = Signal(object)

    SIGNERS = [
        ("Проектная организация", [
            ("org_short", "Организация"), ("org_dir_title1", "Должность"),
            ("org_dir_title2", "Должность, строка 2"), ("org_dir_name", "ФИО руководителя"),
            ("gip_name", "ФИО ГИПа")]),
        ("Заказчик", [
            ("cust_dir_title", "Должность"), ("cust_dir_title2", "Филиал"),
            ("cust_dir_name", "ФИО руководителя")]),
    ]

    def __init__(self, cfg: Config, settings_path: str | None = None):
        super().__init__()
        self.cfg, self.settings_path = cfg, settings_path
        self.files: list[core.FilePreview] = []
        self.edits: dict[str, QLineEdit] = {}
        self.result_paths: list[str] = []
        self.busy = False
        self.setWindowTitle(f"{APP_TITLE} {__version__}")
        for ico in ("app.ico", "app_icon.png"):
            if os.path.exists(os.path.join(RES, ico)):
                self.setWindowIcon(QIcon(os.path.join(RES, ico)))
                break
        self.setAcceptDrops(True)
        self.finished.connect(self._on_finished)
        self._build()
        self.refresh()

    # ---------- построение ----------
    def _build(self):
        root = QWidget(objectName="root")
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(20, 16, 20, 16)
        outer.setSpacing(12)
        body = QHBoxLayout()
        body.setSpacing(16)
        outer.addLayout(body, 1)
        body.addWidget(self._build_files(), 1)
        body.addWidget(self._build_side())
        outer.addWidget(self._build_result())
        bar = QHBoxLayout()
        self.summary = label("", "hint", wrap=True)
        bar.addWidget(self.summary, 1)
        self.go = QPushButton("Собрать комплект", objectName="primary")
        self.go.setDefault(True)
        self.go.clicked.connect(self.on_convert)
        bar.addWidget(self.go)
        outer.addLayout(bar)

    def _build_files(self) -> QWidget:
        self.stack = QStackedWidget()
        self.drop = DropArea(self.pick_files)
        self.stack.addWidget(self.drop)

        panel = QFrame(objectName="panel")
        lay = QVBoxLayout(panel)
        lay.setContentsMargins(16, 14, 16, 14)
        top = QHBoxLayout()
        top.addWidget(label("Что найдено в файлах", "h2"), 1)
        add = QPushButton("Добавить…")
        add.clicked.connect(self.pick_files)
        self.remove_btn = QPushButton("Убрать")
        self.remove_btn.clicked.connect(self.remove_selected)
        clear = QPushButton("Очистить")
        clear.clicked.connect(self.clear_files)
        for b in (add, self.remove_btn, clear):
            top.addWidget(b)
        lay.addLayout(top)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["Смета", "Вид работ", "Без НДС, тыс. руб."])
        self.tree.setIndentation(16)
        self.tree.setFocusPolicy(Qt.StrongFocus)
        self.tree.setTextElideMode(Qt.ElideRight)
        self.tree.itemSelectionChanged.connect(
            lambda: self.remove_btn.setEnabled(bool(self.tree.selectedItems())))
        h = self.tree.header()
        h.setStretchLastSection(False)
        h.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        h.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.tree.headerItem().setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)
        lay.addWidget(self.tree, 1)
        self.warn = label("", "warn", wrap=True)
        lay.addWidget(self.warn)
        self.stack.addWidget(panel)
        return self.stack

    def _build_side(self) -> QWidget:
        side = QWidget(objectName="side")
        lay = QVBoxLayout(side)
        lay.setContentsMargins(0, 0, 6, 0)
        lay.setSpacing(12)

        panel, grid = self._panel("Сводная смета")
        self._field(grid, "vat_pct", "НДС, %", self.cfg.vat_pct)
        self._field(grid, "unit_cost_proj", "Объём проектных работ", "",
                    "Необязательно. Нужен для цены за единицу справа от сводной")
        self.izysk, self.izysk_box = self._extra(
            grid, "Добавить изыскания", "izysk", IZYSK_NAME, "Смета №",
            "Пусто: с листа изысканий")
        self.gosexp, self.gosexp_box = self._extra(
            grid, "Добавить госэкспертизу", "gosexp", GOSEXP_NAME, "", "Можно вписать позже")
        lay.addWidget(panel)

        # подписи меняются редко: показываем кратко, поля — по кнопке
        panel, grid = self._panel("Подписи")
        self.signers_btn = QPushButton("Изменить")
        self.signers_btn.setCheckable(True)
        grid.addWidget(self.signers_btn, 0, 1, alignment=Qt.AlignRight)
        self.signers_text = label("", "hint", wrap=True)
        grid.addWidget(self.signers_text, 1, 0, 1, 2)
        self.signers_box = QWidget()
        inner = QGridLayout(self.signers_box)
        inner.setContentsMargins(0, 0, 0, 0)
        inner.setColumnStretch(1, 1)
        for title, fields in self.SIGNERS:
            inner.addWidget(label(title), inner.rowCount(), 0, 1, 2)
            for key, caption in fields:
                self._field(inner, key, caption, getattr(self.cfg, key))
        grid.addWidget(self.signers_box, 2, 0, 1, 2)
        self.signers_btn.toggled.connect(self._toggle_signers)
        self._toggle_signers(False)
        lay.addWidget(panel)
        lay.addStretch()

        scroll = QScrollArea()
        scroll.setWidget(side)
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.viewport().setAutoFillBackground(False)
        scroll.setFixedWidth(400)
        return scroll

    def _toggle_signers(self, on: bool):
        self.signers_box.setVisible(on)
        self.signers_text.setVisible(not on)
        self.signers_btn.setText("Свернуть" if on else "Изменить")
        t = {k: e.text().strip() for k, e in self.edits.items()}
        self.signers_text.setText(
            f"{t['org_short']}\n{t['org_dir_name']}, ГИП {t['gip_name']}\n\n"
            f"{t['cust_dir_title']} {t['cust_dir_title2']}\n{t['cust_dir_name']}")

    @staticmethod
    def _panel(title: str) -> tuple[QFrame, QGridLayout]:
        panel = QFrame(objectName="panel")
        grid = QGridLayout(panel)
        grid.setContentsMargins(16, 14, 16, 14)
        grid.setVerticalSpacing(8)
        grid.setHorizontalSpacing(10)
        grid.setColumnStretch(1, 1)
        grid.addWidget(label(title, "h2"), 0, 0, 1, 2)
        return panel, grid

    def _field(self, grid: QGridLayout, key: str, caption: str, value: str, tip: str = ""):
        r = grid.rowCount()
        cap = label(caption, "hint", wrap=True)
        cap.setFixedWidth(120)
        edit = QLineEdit(value)
        edit.setCursorPosition(0)
        edit.setAccessibleName(caption)
        edit.setToolTip(tip)
        cap.setBuddy(edit)
        grid.addWidget(cap, r, 0)
        grid.addWidget(edit, r, 1)
        self.edits[key] = edit

    def _extra(self, grid, caption, prefix, name, osn, value_hint):
        """Галочка и поля ручной строки: поля видны, только когда строка нужна."""
        check = QCheckBox(caption)
        grid.addWidget(check, grid.rowCount(), 0, 1, 2)
        box = QWidget()
        inner = QGridLayout(box)
        inner.setContentsMargins(0, 0, 0, 6)
        inner.setColumnStretch(1, 1)
        self._field(inner, f"{prefix}_value", "Сумма, тыс. руб.", "")
        self.edits[f"{prefix}_value"].setPlaceholderText(value_hint)
        self._field(inner, f"{prefix}_osn", "Обоснование", osn)
        self._field(inner, f"{prefix}_name", "Название строки", name)
        self._field(inner, f"unit_cost_{prefix}", "Объём", "", "Необязательно, для цены за единицу")
        grid.addWidget(box, grid.rowCount(), 0, 1, 2)
        box.setVisible(False)
        check.toggled.connect(box.setVisible)
        check.toggled.connect(lambda _on: self.refresh())
        return check, box

    def _build_result(self) -> QWidget:
        self.result = QFrame(objectName="result")
        lay = QHBoxLayout(self.result)
        lay.setContentsMargins(16, 12, 16, 12)
        self.result_text = label("", wrap=True)
        self.result_text.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self.result_text, 1)
        self.open_file = QPushButton("Открыть файл")
        self.open_file.clicked.connect(lambda: self._open(self.result_paths[0]))
        self.open_dir = QPushButton("Открыть папку")
        self.open_dir.clicked.connect(lambda: self._open(os.path.dirname(self.result_paths[0])))
        lay.addWidget(self.open_file)
        lay.addWidget(self.open_dir)
        self.result.hide()
        return self.result

    # ---------- файлы ----------
    def dragEnterEvent(self, e):  # noqa: N802 — имя задаёт Qt
        if not self.busy and any(u.isLocalFile() for u in e.mimeData().urls()):
            restyle(self.drop, "over", "true")
            e.acceptProposedAction()

    def dragLeaveEvent(self, e):  # noqa: N802
        restyle(self.drop, "over", "false")

    def dropEvent(self, e):  # noqa: N802
        restyle(self.drop, "over", "false")
        self.add_files([u.toLocalFile() for u in e.mimeData().urls() if u.isLocalFile()])
        e.acceptProposedAction()

    def pick_files(self):
        start = os.path.dirname(self.files[-1].path) if self.files else ""
        paths, _ = QFileDialog.getOpenFileNames(self, "Выгрузки из Гранд Сметы", start, "Excel (*.xlsx *.xlsm)")
        self.add_files(paths)

    def add_files(self, paths: list[str]):
        known = {os.path.normcase(os.path.abspath(f.path)) for f in self.files}
        for p in paths:
            key = os.path.normcase(os.path.abspath(p))
            if key not in known and os.path.isfile(p):
                known.add(key)
                self.files.append(core.inspect_file(p))
        if paths:
            self.result.hide()
        self.refresh()

    def remove_selected(self):
        drop = set()
        for it in self.tree.selectedItems():
            while it.parent():
                it = it.parent()
            drop.add(self.tree.indexOfTopLevelItem(it))
        self.files = [f for i, f in enumerate(self.files) if i not in drop]
        self.refresh()

    def clear_files(self):
        self.files = []
        self.result.hide()
        self.refresh()

    def ready(self) -> list[core.FilePreview]:
        return [f for f in self.files if not f.error]

    def refresh(self):
        """Перерисовать список, предупреждения и нижнюю строку по текущим файлам."""
        self.stack.setCurrentIndex(1 if self.files else 0)
        self.tree.clear()
        notes: list[str] = []
        for f in self.files:
            top = QTreeWidgetItem([f.name, "" if not f.error else "Не удалось прочитать",
                                   "" if f.error else core.money(f.total)])
            font = QFont(self.font())
            font.setBold(True)
            for c in range(3):
                top.setFont(c, font)
            top.setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)
            top.setToolTip(0, f.path)
            self.tree.addTopLevelItem(top)
            top.setFirstColumnSpanned(False)
            if f.error:
                top.setForeground(1, QColor("#b3261e"))
                notes.append(f"{f.name}: {f.error}")
            for sm in f.smetas:
                kid = QTreeWidgetItem([f"№{sm.number}", core.short_kind(sm.kind),
                                       core.money(sm.subtotal_no_vat)])
                kid.setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)
                kid.setToolTip(1, sm.object_full)
                kid.setToolTip(0, sm.sheet)
                top.addChild(kid)
            top.setExpanded(True)
            notes += f.warnings
            if self.izysk.isChecked() and f.has_izyskaniya:
                notes.append(f"{f.name}: смета изысканий уже есть в файле, а галочка добавит вторую строку")
        self.warn.setText("\n".join(notes))
        self.warn.setVisible(bool(notes))
        self.remove_btn.setEnabled(False)

        ok = self.ready()
        n = sum(len(f.smetas) for f in ok)
        if not self.files:
            self.summary.setText("Подписи и НДС программа запомнит до следующего раза.")
        elif not ok:
            self.summary.setText("Нет файлов, которые можно собрать.")
        elif len(ok) == 1:
            self.summary.setText(f"Смет: {n}. Получится один файл: листы смет и сводная.")
        else:
            self.summary.setText(f"Файлов: {len(ok)}, смет: {n}. На каждый файл получится свой комплект.")
        self.go.setEnabled(bool(ok) and not self.busy)

    # ---------- сборка ----------
    def collect(self) -> Config:
        values = {k: e.text() for k, e in self.edits.items()}
        values["izysk_on"] = self.izysk.isChecked()
        values["gosexp_on"] = self.gosexp.isChecked()
        return config_from_strings(values, self.cfg)

    def bad_number(self) -> str | None:
        """Название первого числового поля, в которое вписано не число."""
        from config import _num
        keys = {"vat_pct": "НДС", "unit_cost_proj": "Объём проектных работ"}
        if self.izysk.isChecked():
            keys |= {"izysk_value": "Сумма изысканий", "unit_cost_izysk": "Объём изысканий"}
        if self.gosexp.isChecked():
            keys |= {"gosexp_value": "Сумма госэкспертизы", "unit_cost_gosexp": "Объём госэкспертизы"}
        for key, name in keys.items():
            text = self.edits[key].text().strip()
            if text and _num(text) is None:
                self.edits[key].setFocus()
                return name
        return None

    def on_convert(self):
        ok = self.ready()
        if not ok or self.busy:
            return
        bad = self.bad_number()
        if bad:
            self.show_result(core.RunResult([], [f"Поле «{bad}»: нужно число, например 1234,56."]))
            return
        if len(ok) == 1:
            target, _ = QFileDialog.getSaveFileName(
                self, "Сохранить комплект", core.suggest_output(ok[0]), "Excel (*.xlsx)")
            if target and not target.lower().endswith(".xlsx"):
                target += ".xlsx"
        else:
            target = QFileDialog.getExistingDirectory(
                self, "Папка для комплектов", os.path.dirname(ok[0].path))
        if target:
            self.start(ok, target)

    def start(self, files: list[core.FilePreview], target: str):
        cfg = self.collect()
        core.save_settings(cfg, self.settings_path)
        self.busy = True
        self.go.setEnabled(False)
        self.go.setText("Собираю…")
        self.result.hide()

        def work():
            try:
                res = core.run(files, target, DONOR_PATH, cfg)
            except Exception as ex:  # noqa: BLE001 — окно не должно зависнуть на «Собираю…»
                res = core.RunResult([], [core.friendly_error(ex)])
            self.finished.emit(res)

        threading.Thread(target=work, daemon=True).start()

    def _on_finished(self, res: core.RunResult):
        self.busy = False
        self.go.setText("Собрать комплект")
        self.refresh()
        self.show_result(res)

    def show_result(self, res: core.RunResult):
        self.result_paths = res.done
        lines = []
        if len(res.done) == 1:
            lines.append(f"Готово: {os.path.basename(res.done[0])}")
        elif res.done:
            lines.append(f"Готово комплектов: {len(res.done)}. Папка: {os.path.dirname(res.done[0])}")
        if res.errors:
            lines.append("Не получилось. " + "\n".join(res.errors))
        self.result_text.setText("\n".join(lines))
        restyle(self.result, "bad", "true" if res.errors else "false")
        self.open_file.setVisible(len(res.done) == 1)
        self.open_dir.setVisible(bool(res.done))
        self.result.show()

    @staticmethod
    def _open(path: str):
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))

    def closeEvent(self, e):  # noqa: N802
        if not self.bad_number():
            core.save_settings(self.collect(), self.settings_path)
        super().closeEvent(e)


def make_app(argv: list[str]) -> QApplication:
    app = QApplication.instance() or QApplication(argv)
    app.setStyle("Fusion")
    ru = QTranslator(app)  # кнопки и меню самого Qt по-русски
    if ru.load("qtbase_ru", QLibraryInfo.path(QLibraryInfo.TranslationsPath)):
        app.installTranslator(ru)
    pal = QPalette()  # светлая тема всегда: бланк и окно выглядят одинаково на любом ПК
    for role, color in ((QPalette.Window, "#f3f5f9"), (QPalette.Base, "#ffffff"),
                        (QPalette.Text, "#1b2330"), (QPalette.WindowText, "#1b2330"),
                        (QPalette.Button, "#ffffff"), (QPalette.ButtonText, "#1b2330"),
                        (QPalette.Highlight, "#2459d6"), (QPalette.HighlightedText, "#ffffff"),
                        (QPalette.PlaceholderText, "#6b7689"), (QPalette.ToolTipBase, "#ffffff"),
                        (QPalette.ToolTipText, "#1b2330")):
        pal.setColor(role, QColor(color))
    app.setPalette(pal)
    font = app.font()
    font.setPointSizeF(10.5 if sys.platform.startswith("win") else 13)
    app.setFont(font)
    for cls in ("QAbstractItemView", "QHeaderView"):  # Windows ставит таблицам свой мелкий шрифт
        app.setFont(font, cls)
    app.setStyleSheet(STYLE)
    return app


def self_test(source: str, target: str) -> int:
    """Проверка готовой сборки: поднять окно, разобрать выгрузку, собрать комплект."""
    make_app(sys.argv[:1])
    win = MainWindow(core.bundled_config(RES))
    win.show()
    win.add_files([source])
    res = core.run(win.ready(), target, DONOR_PATH, win.collect()) if win.ready() else None
    return 0 if res and res.done and not res.errors else 1


def main():
    if len(sys.argv) == 4 and sys.argv[1] == "--self-test":
        return self_test(sys.argv[2], sys.argv[3])
    if sys.platform.startswith("win"):  # иначе в панели задач стандартная иконка
        import ctypes
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("neuroestimate.smeta.converter")
        except Exception:  # noqa: BLE001
            pass
    app = make_app(sys.argv)
    win = MainWindow(core.load_settings(core.bundled_config(RES)))
    win.resize(1120, 760)
    win.setMinimumSize(880, 560)
    win.show()
    if not os.path.exists(core.settings_path()):  # первый запуск: реквизиты надо проверить
        win.signers_btn.setChecked(True)
    win.add_files(sys.argv[1:])  # файлы, перетащенные на значок программы
    return app.exec()


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as ex:  # без консоли трейсбек не виден — лог рядом с настройками и окно
        import traceback
        log = os.path.join(os.path.dirname(core.settings_path()), "error.log")
        try:
            os.makedirs(os.path.dirname(log), exist_ok=True)
            with open(log, "w", encoding="utf-8") as f:
                traceback.print_exc(file=f)
        except OSError:
            pass
        QApplication.instance() or QApplication(sys.argv)
        QMessageBox.critical(None, "Ошибка запуска", f"{ex}\n\nПодробности: {log}")
        raise
