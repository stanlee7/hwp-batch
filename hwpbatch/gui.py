# -*- coding: utf-8 -*-
"""HWP 자동화 도구 GUI (PySide6).

탭 1: 대량 생성 — 엑셀 명단 + HWP 템플릿 -> 개별 문서 생성
탭 2: 일괄 변환 — HWP/HWPX 여러 개 -> PDF 등으로 변환
"""
import os
import sys

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QFileDialog, QGridLayout, QGroupBox,
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QMainWindow, QMessageBox,
    QPlainTextEdit, QProgressBar, QPushButton, QTableWidget, QTableWidgetItem,
    QTabWidget, QVBoxLayout, QWidget,
)

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from hwpbatch.engine import HwpEngine, read_excel  # noqa: E402

APP_TITLE = "HWP 배치 — 대량 생성·일괄 변환"


def resource_path(name: str):
    """개발/PyInstaller 양쪽에서 리소스 파일 경로를 찾는다."""
    candidates = []
    if getattr(sys, "frozen", False):
        candidates.append(os.path.join(os.path.dirname(sys.executable), name))
        if hasattr(sys, "_MEIPASS"):
            candidates.append(os.path.join(sys._MEIPASS, name))
    candidates.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", name))
    for c in candidates:
        if os.path.exists(c):
            return os.path.abspath(c)
    return None


def open_folder(path: str):
    if path and os.path.isdir(path):
        os.startfile(path)


class MergeWorker(QThread):
    progressed = Signal(int, int, str)
    done = Signal(list)
    failed = Signal(str)

    def __init__(self, template, rows, out_dir, formats, pattern, parent=None):
        super().__init__(parent)
        self.template, self.rows, self.out_dir = template, rows, out_dir
        self.formats, self.pattern = formats, pattern
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        import pythoncom
        pythoncom.CoInitialize()
        try:
            with HwpEngine(visible=False) as eng:
                res = eng.mail_merge(
                    self.template, self.rows, self.out_dir,
                    formats=self.formats, name_pattern=self.pattern,
                    progress=lambda d, t, n: self.progressed.emit(d, t, n),
                    cancel=lambda: self._cancel,
                )
            self.done.emit(res)
        except Exception as e:
            self.failed.emit(str(e))
        finally:
            pythoncom.CoUninitialize()


class ConvertWorker(QThread):
    progressed = Signal(int, int, str)
    done = Signal(list)
    failed = Signal(str)

    def __init__(self, files, out_dir, fmt, parent=None):
        super().__init__(parent)
        self.files, self.out_dir, self.fmt = files, out_dir, fmt
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        import pythoncom
        pythoncom.CoInitialize()
        try:
            with HwpEngine(visible=False) as eng:
                res = eng.batch_convert(
                    self.files, self.out_dir, fmt=self.fmt,
                    progress=lambda d, t, n: self.progressed.emit(d, t, n),
                    cancel=lambda: self._cancel,
                )
            self.done.emit(res)
        except Exception as e:
            self.failed.emit(str(e))
        finally:
            pythoncom.CoUninitialize()


def pick_file(parent, label, filt):
    path, _ = QFileDialog.getOpenFileName(parent, label, "", filt)
    return path


def pick_dir(parent, label):
    return QFileDialog.getExistingDirectory(parent, label)


class MergeTab(QWidget):
    def __init__(self):
        super().__init__()
        self.rows, self.headers = [], []
        self.worker = None

        root = QVBoxLayout(self)

        box = QGroupBox("1) 파일 선택")
        grid = QGridLayout(box)
        self.template_edit = QLineEdit(); self.template_edit.setPlaceholderText("HWP 템플릿 ({{컬럼명}} 자리표시 포함)")
        self.excel_edit = QLineEdit(); self.excel_edit.setPlaceholderText("엑셀 명단 (첫 행 = 컬럼명)")
        self.out_edit = QLineEdit(); self.out_edit.setPlaceholderText("저장 폴더")
        for r, (edit, label, slot) in enumerate([
            (self.template_edit, "템플릿", self.choose_template),
            (self.excel_edit, "엑셀", self.choose_excel),
            (self.out_edit, "저장 폴더", self.choose_out),
        ]):
            btn = QPushButton("찾아보기…"); btn.clicked.connect(slot)
            grid.addWidget(QLabel(label), r, 0)
            grid.addWidget(edit, r, 1)
            grid.addWidget(btn, r, 2)
        root.addWidget(box)

        opt = QGroupBox("2) 옵션")
        h = QHBoxLayout(opt)
        h.addWidget(QLabel("파일명 패턴:"))
        self.pattern_edit = QLineEdit()
        self.pattern_edit.setPlaceholderText("예: {이름}_수료증")
        h.addWidget(self.pattern_edit, 1)
        self.chk_pdf = QCheckBox("PDF"); self.chk_pdf.setChecked(True)
        self.chk_hwp = QCheckBox("HWP")
        h.addWidget(self.chk_pdf); h.addWidget(self.chk_hwp)
        root.addWidget(opt)

        self.preview = QTableWidget()
        self.preview.setEditTriggers(QTableWidget.NoEditTriggers)
        root.addWidget(self.preview, 1)

        run_row = QHBoxLayout()
        self.run_btn = QPushButton("대량 생성 시작")
        self.run_btn.clicked.connect(self.start)
        self.cancel_btn = QPushButton("중지"); self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(self.cancel)
        self.open_btn = QPushButton("결과 폴더 열기")
        self.open_btn.clicked.connect(lambda: open_folder(self.out_edit.text().strip()))
        run_row.addWidget(self.run_btn); run_row.addWidget(self.cancel_btn)
        run_row.addWidget(self.open_btn)
        root.addLayout(run_row)

        self.progress = QProgressBar()
        root.addWidget(self.progress)
        self.log = QPlainTextEdit(); self.log.setReadOnly(True); self.log.setMaximumHeight(120)
        root.addWidget(self.log)

    # --- 파일 선택 ---
    def choose_template(self):
        p = pick_file(self, "HWP 템플릿 선택", "한글 문서 (*.hwp *.hwpx)")
        if p:
            self.template_edit.setText(p)
            if not self.out_edit.text().strip():
                self.out_edit.setText(os.path.join(os.path.dirname(p), "출력"))

    def choose_excel(self):
        p = pick_file(self, "엑셀 명단 선택", "엑셀 (*.xlsx *.xlsm)")
        if not p:
            return
        self.excel_edit.setText(p)
        try:
            self.headers, self.rows = read_excel(p)
        except Exception as e:
            QMessageBox.warning(self, "엑셀 읽기 실패", str(e))
            return
        self.preview.setColumnCount(len(self.headers))
        self.preview.setHorizontalHeaderLabels(self.headers)
        show = self.rows[:50]
        self.preview.setRowCount(len(show))
        for r, row in enumerate(show):
            for c, h in enumerate(self.headers):
                self.preview.setItem(r, c, QTableWidgetItem(row.get(h, "")))
        if self.headers and not self.pattern_edit.text():
            self.pattern_edit.setText("{%s}_문서" % self.headers[0])
        self.log.appendPlainText(
            f"명단 {len(self.rows)}건 로드. 템플릿에 쓸 자리표시: "
            + ", ".join("{{%s}}" % h for h in self.headers))

    def choose_out(self):
        p = pick_dir(self, "저장 폴더 선택")
        if p:
            self.out_edit.setText(p)

    # --- 실행 ---
    def start(self):
        template, out_dir = self.template_edit.text().strip(), self.out_edit.text().strip()
        formats = [f for f, c in (("pdf", self.chk_pdf), ("hwp", self.chk_hwp)) if c.isChecked()]
        if not (template and os.path.exists(template)):
            QMessageBox.warning(self, "확인", "템플릿 파일을 선택하세요."); return
        if not self.rows:
            QMessageBox.warning(self, "확인", "엑셀 명단을 선택하세요."); return
        if not out_dir:
            QMessageBox.warning(self, "확인", "저장 폴더를 선택하세요."); return
        if not formats:
            QMessageBox.warning(self, "확인", "저장 형식을 하나 이상 선택하세요."); return

        self.progress.setMaximum(len(self.rows)); self.progress.setValue(0)
        self.run_btn.setEnabled(False); self.cancel_btn.setEnabled(True)
        self.worker = MergeWorker(template, self.rows, out_dir, formats,
                                  self.pattern_edit.text().strip())
        self.worker.progressed.connect(self.on_progress)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_failed)
        self.worker.start()

    def cancel(self):
        if self.worker:
            self.worker.cancel()
            self.log.appendPlainText("중지 요청됨 — 현재 문서까지 마치고 멈춥니다.")

    def on_progress(self, done, total, name):
        self.progress.setValue(done)
        self.log.appendPlainText(f"[{done}/{total}] {name}")

    def on_done(self, results):
        errs = [r for r in results if r["error"]]
        self.log.appendPlainText(
            f"완료: 성공 {len(results) - len(errs)} / 실패 {len(errs)}")
        for r in errs:
            self.log.appendPlainText(f"  실패(행 {r['index'] + 1}): {r['error']}")
        self.run_btn.setEnabled(True); self.cancel_btn.setEnabled(False)

    def on_failed(self, msg):
        QMessageBox.critical(self, "오류", msg)
        self.run_btn.setEnabled(True); self.cancel_btn.setEnabled(False)


class ConvertTab(QWidget):
    def __init__(self):
        super().__init__()
        self.worker = None
        root = QVBoxLayout(self)

        btn_row = QHBoxLayout()
        add_files = QPushButton("파일 추가…"); add_files.clicked.connect(self.add_files)
        add_dir = QPushButton("폴더 추가…"); add_dir.clicked.connect(self.add_dir)
        clear = QPushButton("목록 비우기"); clear.clicked.connect(lambda: self.listw.clear())
        btn_row.addWidget(add_files); btn_row.addWidget(add_dir); btn_row.addWidget(clear); btn_row.addStretch()
        root.addLayout(btn_row)

        self.listw = QListWidget()
        root.addWidget(self.listw, 1)

        opt_row = QHBoxLayout()
        opt_row.addWidget(QLabel("변환 형식:"))
        self.fmt_combo = QComboBox(); self.fmt_combo.addItems(["pdf", "hwpx", "hwp"])
        opt_row.addWidget(self.fmt_combo)
        opt_row.addWidget(QLabel("저장 폴더:"))
        self.out_edit = QLineEdit()
        opt_row.addWidget(self.out_edit, 1)
        out_btn = QPushButton("찾아보기…")
        out_btn.clicked.connect(self.choose_out)
        opt_row.addWidget(out_btn)
        root.addLayout(opt_row)

        run_row = QHBoxLayout()
        self.run_btn = QPushButton("일괄 변환 시작"); self.run_btn.clicked.connect(self.start)
        self.cancel_btn = QPushButton("중지"); self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(lambda: self.worker and self.worker.cancel())
        self.open_btn = QPushButton("결과 폴더 열기")
        self.open_btn.clicked.connect(lambda: open_folder(self.out_edit.text().strip()))
        run_row.addWidget(self.run_btn); run_row.addWidget(self.cancel_btn)
        run_row.addWidget(self.open_btn)
        root.addLayout(run_row)

        self.progress = QProgressBar()
        root.addWidget(self.progress)
        self.log = QPlainTextEdit(); self.log.setReadOnly(True); self.log.setMaximumHeight(120)
        root.addWidget(self.log)

    def add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "HWP 파일 선택", "", "한글 문서 (*.hwp *.hwpx)")
        for p in paths:
            self.listw.addItem(p)

    def add_dir(self):
        d = pick_dir(self, "폴더 선택")
        if not d:
            return
        n = 0
        for root_, _, files in os.walk(d):
            for f in files:
                if f.lower().endswith((".hwp", ".hwpx")):
                    self.listw.addItem(os.path.join(root_, f)); n += 1
        self.log.appendPlainText(f"폴더에서 {n}개 추가")

    def choose_out(self):
        p = pick_dir(self, "저장 폴더 선택")
        if p:
            self.out_edit.setText(p)

    def start(self):
        files = [self.listw.item(i).text() for i in range(self.listw.count())]
        out_dir = self.out_edit.text().strip()
        if not files:
            QMessageBox.warning(self, "확인", "변환할 파일을 추가하세요."); return
        if not out_dir:
            QMessageBox.warning(self, "확인", "저장 폴더를 선택하세요."); return
        self.progress.setMaximum(len(files)); self.progress.setValue(0)
        self.run_btn.setEnabled(False); self.cancel_btn.setEnabled(True)
        self.worker = ConvertWorker(files, out_dir, self.fmt_combo.currentText())
        self.worker.progressed.connect(self.on_progress)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_failed)
        self.worker.start()

    def on_progress(self, done, total, name):
        self.progress.setValue(done)
        self.log.appendPlainText(f"[{done}/{total}] {name}")

    def on_done(self, results):
        errs = [r for r in results if r["error"]]
        self.log.appendPlainText(f"완료: 성공 {len(results) - len(errs)} / 실패 {len(errs)}")
        for r in errs:
            self.log.appendPlainText(f"  실패: {os.path.basename(r['src'])} — {r['error']}")
        self.run_btn.setEnabled(True); self.cancel_btn.setEnabled(False)

    def on_failed(self, msg):
        QMessageBox.critical(self, "오류", msg)
        self.run_btn.setEnabled(True); self.cancel_btn.setEnabled(False)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        icon = resource_path("app.ico")
        if icon:
            from PySide6.QtGui import QIcon
            self.setWindowIcon(QIcon(icon))
        self.resize(820, 640)
        tabs = QTabWidget()
        tabs.addTab(MergeTab(), "대량 생성 (엑셀 → 문서)")
        tabs.addTab(ConvertTab(), "일괄 변환 (HWP → PDF)")
        self.setCentralWidget(tabs)


def main():
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
