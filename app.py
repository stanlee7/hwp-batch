# -*- coding: utf-8 -*-
"""HWP 배치 실행 진입점 (PyInstaller 대상).

--selftest : GUI 없이 한/글 COM 미니 머지를 돌려 빌드를 검증한다.
             결과는 %TEMP%\\hwpbatch_selftest.log 에 기록된다.
"""
import sys


def main():
    if "--selftest" in sys.argv:
        import pythoncom
        pythoncom.CoInitialize()
        try:
            from hwpbatch.engine import selftest
            ok = selftest()
        finally:
            pythoncom.CoUninitialize()
        sys.exit(0 if ok else 1)

    from hwpbatch.gui import main as gui_main
    gui_main()


if __name__ == "__main__":
    main()
