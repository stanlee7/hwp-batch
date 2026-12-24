# -*- coding: utf-8 -*-
"""배포용 샘플 파일 생성: 샘플/수료증_템플릿.hwp + 샘플/명단.xlsx"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl
from hwpbatch.engine import HwpEngine

SAMPLE_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "샘플")
TEMPLATE = os.path.join(SAMPLE_DIR, "수료증_템플릿.hwp")
EXCEL = os.path.join(SAMPLE_DIR, "명단.xlsx")

PEOPLE = [
    ("홍길동", "AI 업무자동화 실무", "2026.05.01 ~ 2026.06.10", "제2026-001호"),
    ("김영희", "AI 업무자동화 실무", "2026.05.01 ~ 2026.06.10", "제2026-002호"),
    ("이철수", "데이터 분석 입문", "2026.04.01 ~ 2026.05.10", "제2026-003호"),
    ("박민수", "데이터 분석 입문", "2026.04.01 ~ 2026.05.10", "제2026-004호"),
    ("최지우", "프롬프트 엔지니어링", "2026.06.01 ~ 2026.06.30", "제2026-005호"),
    ("정다은", "프롬프트 엔지니어링", "2026.06.01 ~ 2026.06.30", "제2026-006호"),
    ("강현우", "엑셀 자동화 마스터", "2026.03.02 ~ 2026.03.31", "제2026-007호"),
    ("윤서연", "엑셀 자동화 마스터", "2026.03.02 ~ 2026.03.31", "제2026-008호"),
    ("임도현", "챗GPT 업무활용", "2026.05.15 ~ 2026.06.05", "제2026-009호"),
    ("한소희", "챗GPT 업무활용", "2026.05.15 ~ 2026.06.05", "제2026-010호"),
]


def main():
    os.makedirs(SAMPLE_DIR, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["이름", "과정", "기간", "수료번호"])
    for p in PEOPLE:
        ws.append(list(p))
    for col, width in zip("ABCD", (12, 24, 26, 16)):
        ws.column_dimensions[col].width = width
    wb.save(EXCEL)
    print("excel:", EXCEL)

    with HwpEngine(visible=False) as eng:
        hwp = eng.hwp
        lines = [
            "{{수료번호}}",
            "",
            "수  료  증",
            "",
            "",
            "성        명 :  {{이름}}",
            "과   정   명 :  {{과정}}",
            "교 육 기 간 :  {{기간}}",
            "",
            "",
            "위 사람은 본 기관에서 시행한 상기 교육과정을",
            "성실히 이수하였으므로 이 증서를 수여합니다.",
            "",
            "",
            "2026년  6월  10일",
            "",
            "○ ○ 교 육 원 장",
        ]
        for i, line in enumerate(lines):
            hwp.insert_text(line)
            if i < len(lines) - 1:
                hwp.HAction.Run("BreakPara")
        eng._save(TEMPLATE, "hwp")
    print("template:", TEMPLATE, os.path.exists(TEMPLATE))


if __name__ == "__main__":
    main()
