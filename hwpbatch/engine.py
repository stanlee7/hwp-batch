# -*- coding: utf-8 -*-
"""HWP 자동화 코어 엔진.

한컴오피스(한글)를 COM으로 조종한다. 이 모듈을 사용하는 스레드는
COM 초기화(pythoncom.CoInitialize)가 되어 있어야 하며, HwpEngine 인스턴스는
생성한 스레드에서만 사용해야 한다.
"""
import os
import re
import sys
from typing import Callable, Optional

import openpyxl


def _ensure_com_env():
    """PyInstaller 빌드에서 win32com이 캐시(gen_py)를 쓸 수 있는 경로로 돌린다."""
    if getattr(sys, "frozen", False):
        import tempfile
        import win32com
        gen = os.path.join(tempfile.gettempdir(), "hwpbatch_gen_py")
        os.makedirs(gen, exist_ok=True)
        win32com.__gen_path__ = gen
        try:
            import win32com.gen_py
            win32com.gen_py.__path__ = [gen]
        except ImportError:
            sys.modules["win32com.gen_py"] = type(sys)("win32com.gen_py")
            sys.modules["win32com.gen_py"].__path__ = [gen]
        import win32com.client.gencache
        win32com.client.gencache.is_readonly = False
        win32com.client.gencache.GetGeneratePath()

# 한/글 SaveAs 포맷 문자열 매핑 (확장자 -> COM format 인자)
FORMAT_MAP = {
    "pdf": "PDF",
    "hwp": "HWP",
    "hwpx": "HWPX",
}

PLACEHOLDER_PREFIX = "{{"
PLACEHOLDER_SUFFIX = "}}"

ProgressCb = Optional[Callable[[int, int, str], None]]
CancelCb = Optional[Callable[[], bool]]

_ILLEGAL_FILENAME = re.compile(r'[\\/:*?"<>|\r\n\t]')


def sanitize_filename(name: str) -> str:
    name = _ILLEGAL_FILENAME.sub("_", str(name)).strip().rstrip(".")
    return name[:120] or "문서"


def read_excel(path: str):
    """첫 행을 헤더로 읽어 (headers, rows[dict]) 반환. 빈 행은 건너뛴다."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    try:
        header_row = next(rows_iter)
    except StopIteration:
        wb.close()
        return [], []
    headers = [str(h).strip() for h in header_row if h is not None and str(h).strip()]
    n = len(headers)
    rows = []
    for raw in rows_iter:
        if raw is None or all(v is None or str(v).strip() == "" for v in raw[:n]):
            continue
        row = {}
        for i, h in enumerate(headers):
            v = raw[i] if i < len(raw) else None
            row[h] = "" if v is None else str(v).strip()
        rows.append(row)
    wb.close()
    return headers, rows


def build_filename(pattern: str, row: dict, index: int) -> str:
    """'{이름}_수료증' 형태의 패턴을 행 데이터로 채운다."""
    def repl(m):
        return row.get(m.group(1), "")
    name = re.sub(r"\{([^{}]+)\}", repl, pattern).strip()
    if not name:
        name = f"문서_{index + 1}"
    return sanitize_filename(name)


def selftest(log_path: str = None) -> bool:
    """패키징된 exe 검증용 진입점. 결과를 로그 파일에 남기고 성공 여부 반환."""
    import tempfile
    if log_path is None:
        log_path = os.path.join(tempfile.gettempdir(), "hwpbatch_selftest.log")
    lines = []
    ok = False
    try:
        with HwpEngine(visible=False) as eng:
            results = eng.selftest_run()
        for r in results:
            f = r["files"][0] if r["files"] else None
            size = os.path.getsize(f) if f and os.path.exists(f) else 0
            lines.append(f"row {r['index']}: name={r['name']} err={r['error']} pdf={size}B")
        ok = len(results) == 2 and all(
            not r["error"] and r["files"] and os.path.getsize(r["files"][0]) > 500
            for r in results)
    except Exception:
        import traceback
        lines.append(traceback.format_exc())
    lines.append("SELFTEST: " + ("SUCCESS" if ok else "FAIL"))
    try:
        with open(log_path, "w", encoding="utf-8") as fp:
            fp.write("\n".join(lines))
    except OSError:
        pass
    print("\n".join(lines))
    return ok


class HwpEngine:
    """한/글 COM 인스턴스 하나를 감싸는 엔진. with 문 사용 가능."""

    def __init__(self, visible: bool = False):
        _ensure_com_env()
        from pyhwpx import Hwp
        self.hwp = Hwp(new=True, visible=visible)

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    def close(self):
        try:
            self.hwp.quit()
        except Exception:
            pass

    # ----- 내부 동작 -----
    def _replace_all(self, src: str, dst: str):
        hwp = self.hwp
        try:
            hwp.find_replace_all(src, dst)
            return
        except Exception:
            pass
        pset = hwp.HParameterSet.HFindReplace
        hwp.HAction.GetDefault("AllReplace", pset.HSet)
        pset.FindString = src
        pset.ReplaceString = dst
        pset.IgnoreMessage = 1
        hwp.HAction.Execute("AllReplace", pset.HSet)

    def _save(self, path: str, fmt: str):
        com_fmt = FORMAT_MAP[fmt]
        try:
            self.hwp.save_as(path, format=com_fmt)
        except Exception:
            self.hwp.SaveAs(path, com_fmt, "")

    def extract_text(self) -> str:
        for fn in (lambda: self.hwp.GetTextFile("TEXT", ""),
                   lambda: self.hwp.get_text_file("TEXT", "")):
            try:
                t = fn()
                if t:
                    return t
            except Exception:
                continue
        return ""

    # ----- 공개 기능 -----
    def mail_merge(self, template_path: str, rows: list, out_dir: str,
                   formats=("pdf",), name_pattern: str = "",
                   progress: ProgressCb = None, cancel: CancelCb = None) -> list:
        """엑셀 행마다 템플릿의 {{컬럼}} 자리를 채워 문서를 생성한다.

        반환: [{"index", "name", "files": [경로...], "error": str|None}, ...]
        """
        template_path = os.path.abspath(template_path)
        out_dir = os.path.abspath(out_dir)
        os.makedirs(out_dir, exist_ok=True)
        results = []
        total = len(rows)
        used_names = set()
        for i, row in enumerate(rows):
            if cancel and cancel():
                break
            item = {"index": i, "name": "", "files": [], "error": None}
            try:
                self.hwp.open(template_path)
                for key, value in row.items():
                    placeholder = f"{PLACEHOLDER_PREFIX}{key}{PLACEHOLDER_SUFFIX}"
                    self._replace_all(placeholder, str(value))
                base = build_filename(name_pattern, row, i) if name_pattern \
                    else sanitize_filename("_".join(str(v) for v in list(row.values())[:1]) or f"문서_{i + 1}")
                # 중복 이름 처리
                candidate = base
                k = 2
                while candidate.lower() in used_names:
                    candidate = f"{base}({k})"
                    k += 1
                used_names.add(candidate.lower())
                item["name"] = candidate
                for fmt in formats:
                    out_path = os.path.join(out_dir, f"{candidate}.{fmt}")
                    self._save(out_path, fmt)
                    item["files"].append(out_path)
            except Exception as e:
                item["error"] = str(e)
            results.append(item)
            if progress:
                progress(i + 1, total, item["name"] or f"행 {i + 1}")
        return results

    def selftest_run(self) -> list:
        """빌드 검증용 미니 머지: 임시 템플릿 1개 + 2행 -> PDF 2장."""
        import tempfile
        tmp = tempfile.mkdtemp(prefix="hwpbatch_selftest_")
        template = os.path.join(tmp, "template.hwp")
        lines = ["성명: {{이름}}", "과정: {{과정}}"]
        for i, line in enumerate(lines):
            self.hwp.insert_text(line)
            if i < len(lines) - 1:
                self.hwp.HAction.Run("BreakPara")
        self._save(template, "hwp")
        rows = [{"이름": "홍길동", "과정": "셀프테스트"},
                {"이름": "김영희", "과정": "셀프테스트"}]
        return self.mail_merge(template, rows, os.path.join(tmp, "out"),
                               formats=("pdf",), name_pattern="{이름}")

    def batch_convert(self, files: list, out_dir: str, fmt: str = "pdf",
                      progress: ProgressCb = None, cancel: CancelCb = None) -> list:
        """HWP/HWPX 파일들을 지정 포맷으로 일괄 변환한다."""
        out_dir = os.path.abspath(out_dir)
        os.makedirs(out_dir, exist_ok=True)
        results = []
        total = len(files)
        for i, src in enumerate(files):
            if cancel and cancel():
                break
            src = os.path.abspath(src)
            stem = os.path.splitext(os.path.basename(src))[0]
            out_path = os.path.join(out_dir, f"{stem}.{fmt}")
            item = {"index": i, "src": src, "out": out_path, "error": None}
            try:
                self.hwp.open(src)
                self._save(out_path, fmt)
            except Exception as e:
                item["error"] = str(e)
            results.append(item)
            if progress:
                progress(i + 1, total, os.path.basename(src))
        return results
