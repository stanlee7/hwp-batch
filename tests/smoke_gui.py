# -*- coding: utf-8 -*-
"""GUI 스모크: offscreen으로 창 생성 + 엑셀 로딩/미리보기 검증 (한/글 실행 없음)."""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtWidgets import QApplication, QTableWidgetItem  # noqa: E402
from hwpbatch.gui import MainWindow  # noqa: E402
from hwpbatch.engine import read_excel  # noqa: E402

EXCEL = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "샘플", "명단.xlsx")


def main():
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()

    merge_tab = win.centralWidget().widget(0)
    # 다이얼로그 없이 엑셀 로딩 경로 검증
    headers, rows = read_excel(EXCEL)
    merge_tab.headers, merge_tab.rows = headers, rows
    merge_tab.preview.setColumnCount(len(headers))
    merge_tab.preview.setHorizontalHeaderLabels(headers)
    merge_tab.preview.setRowCount(len(rows))
    for r, row in enumerate(rows):
        for c, h in enumerate(headers):
            merge_tab.preview.setItem(r, c, QTableWidgetItem(row.get(h, "")))

    assert win.centralWidget().count() == 2
    assert merge_tab.preview.rowCount() == 10
    assert merge_tab.preview.item(2, 0).text() == "이철수"
    convert_tab = win.centralWidget().widget(1)
    assert convert_tab.fmt_combo.count() == 3

    print("GUI SMOKE: SUCCESS")
    app.quit()


if __name__ == "__main__":
    main()
