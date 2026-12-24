# -*- coding: utf-8 -*-
"""엔진 E2E: 샘플 엑셀 5명 -> 대량 생성(pdf+hwp) -> 일괄 변환 검증."""
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl
from hwpbatch.engine import HwpEngine, read_excel

BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "work")
TEMPLATE = os.path.join(BASE, "template.hwp")
EXCEL = os.path.join(BASE, "sample.xlsx")
MERGE_OUT = os.path.join(BASE, "merge_out")
CONV_OUT = os.path.join(BASE, "conv_out")

PEOPLE = [
    ("홍길동", "AI 업무자동화 실무", "2026.05.01~06.10"),
    ("김영희", "AI 업무자동화 실무", "2026.05.01~06.10"),
    ("이철수", "데이터 분석 입문", "2026.04.01~05.10"),
    ("박민수", "데이터 분석 입문", "2026.04.01~05.10"),
    ("최지우", "프롬프트 엔지니어링", "2026.06.01~06.30"),
]


def make_sample_excel():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["이름", "과정", "기간"])
    for p in PEOPLE:
        ws.append(list(p))
    wb.save(EXCEL)


def make_template(engine):
    hwp = engine.hwp
    lines = ["수  료  증", "", "성명: {{이름}}", "과정명: {{과정}}", "교육기간: {{기간}}",
             "", "위 사람은 상기 과정을 성실히 수료하였기에 이 증서를 수여합니다."]
    for i, line in enumerate(lines):
        hwp.insert_text(line)
        if i < len(lines) - 1:
            hwp.HAction.Run("BreakPara")
    engine._save(TEMPLATE, "hwp")


def main():
    if os.path.exists(BASE):
        shutil.rmtree(BASE)
    os.makedirs(BASE)
    make_sample_excel()

    headers, rows = read_excel(EXCEL)
    assert headers == ["이름", "과정", "기간"], headers
    assert len(rows) == 5, rows

    fails = []
    with HwpEngine(visible=False) as eng:
        make_template(eng)
        assert os.path.exists(TEMPLATE)

        results = eng.mail_merge(
            TEMPLATE, rows, MERGE_OUT, formats=("pdf", "hwp"),
            name_pattern="{이름}_수료증",
            progress=lambda d, t, n: print(f"  merge {d}/{t} {n}"),
        )
        for r in results:
            if r["error"]:
                fails.append(f"merge row {r['index']}: {r['error']}")
            for f in r["files"]:
                if not os.path.exists(f) or os.path.getsize(f) < 500:
                    fails.append(f"missing/empty: {f}")

        # 내용 검증: 3번째 사람 HWP 열어 치환 확인
        eng.hwp.open(os.path.join(MERGE_OUT, "이철수_수료증.hwp"))
        text = eng.extract_text()
        if "이철수" not in text or "데이터 분석 입문" not in text or "{{" in text:
            fails.append(f"content check failed: {text[:200]!r}")

        # 일괄 변환: 생성된 hwp 5개 -> pdf
        hwp_files = sorted(
            os.path.join(MERGE_OUT, f) for f in os.listdir(MERGE_OUT) if f.endswith(".hwp")
        )
        conv = eng.batch_convert(
            hwp_files, CONV_OUT, fmt="pdf",
            progress=lambda d, t, n: print(f"  convert {d}/{t} {n}"),
        )
        for r in conv:
            if r["error"]:
                fails.append(f"convert {r['src']}: {r['error']}")
            elif not os.path.exists(r["out"]) or os.path.getsize(r["out"]) < 500:
                fails.append(f"convert output missing: {r['out']}")

    n_pdf = len([f for f in os.listdir(MERGE_OUT) if f.endswith(".pdf")])
    n_hwp = len([f for f in os.listdir(MERGE_OUT) if f.endswith(".hwp")])
    n_conv = len(os.listdir(CONV_OUT)) if os.path.exists(CONV_OUT) else 0
    print(f"merge_out: {n_pdf} pdf / {n_hwp} hwp, conv_out: {n_conv} pdf")
    if n_pdf != 5 or n_hwp != 5 or n_conv != 5:
        fails.append("file count mismatch")

    if fails:
        print("E2E: FAIL")
        for f in fails:
            print(" -", f)
        sys.exit(1)
    print("E2E: SUCCESS")


if __name__ == "__main__":
    main()
