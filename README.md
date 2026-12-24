# HWP 배치 (HwpBatch)

> **수료증·공문 수백 장을 한/글에서 한 장씩 고치고, PDF로 하나씩 저장하던 일을 한 번에 끝냅니다.**

한컴오피스 한/글 문서를 **대량 생성·일괄 변환**하는 무료 Windows 프로그램입니다.
API 키·서버·인터넷 연결 없이 100% 내 PC에서만 동작합니다.

## 사용 모습

<!-- 사용 GIF 준비 중 -->

## 내려받기

- 👉 **[최신 버전 다운로드 (Releases)](https://github.com/stanlee7/hwp-batch/releases/latest)** — zip을 풀고 `HwpBatch.exe` 실행, 별도 설치 없음
- 소개 페이지: [hwp-batch.vercel.app](https://hwp-batch.vercel.app)

## 주요 기능

- **대량 생성 (메일머지)** — 엑셀 명단 + `{{컬럼명}}` 자리표시가 든 HWP 템플릿으로 수료증·공문·계약서 등을 한 번에 수십~수백 장 생성 (HWP/PDF)
- **일괄 변환** — HWP/HWPX 파일 여러 개를 PDF/HWPX로 한 번에 변환 (폴더째 추가 가능)

## 요구사항

- Windows 10/11
- 한컴오피스 한/글 설치 (프로그램이 한/글을 자동으로 조종해 문서를 처리합니다)

## 사용법

1. `HwpBatch.exe` 실행
2. **대량 생성**: HWP 템플릿에 `{{이름}}` `{{날짜}}` 같은 자리표시를 넣고, 같은 컬럼명을 가진 엑셀 파일과 함께 지정 → 출력 형식(HWP/PDF) 선택 → 실행
3. **일괄 변환**: 변환할 HWP 파일들(또는 폴더)을 추가 → 대상 형식 선택 → 실행

## 소스로 실행하기

Windows와 한컴오피스 한/글, Python 3.10 이상이 필요합니다.

```
pip install -r requirements.txt
python app.py
```

연습용 파일은 `샘플/` 폴더에 있습니다(명단은 모두 가상 인물입니다).

- `hwpbatch/engine.py`: 한/글 제어, 엑셀 읽기, 파일 이름 만들기
- `hwpbatch/gui.py`: 화면
- `tests/smoke_gui.py`: 화면 시험 (한/글 없이 실행 가능)
- `tests/e2e_engine.py`: 문서 생성과 변환 시험 (한/글 필요)

exe로 묶으려면 `pip install pyinstaller` 뒤 `pyinstaller HwpBatch.spec`을 실행합니다.

## 자주 묻는 질문

**Q. Windows Defender / 백신이 경고해요.**
서명되지 않은 새 프로그램이라 나오는 일반적인 경고입니다. "추가 정보 → 실행"으로 진행할 수 있습니다.

**Q. 한/글이 없으면 쓸 수 있나요?**
아니요. 이 프로그램은 PC에 설치된 한/글을 자동화하는 방식이라 한컴오피스가 반드시 필요합니다.

**Q. 문서가 외부로 전송되나요?**
아니요. 모든 처리는 로컬에서만 이루어지며 네트워크 통신이 없습니다.

## 버그 제보

버그 제보·기능 제안은 [Issues](https://github.com/stanlee7/hwp-batch/issues)에 남겨주세요.

## 라이선스

소스 코드는 [MIT 라이선스](LICENSE)입니다. 누구나 쓰고, 고치고, 다시 배포할 수 있습니다.
화면은 PySide6(LGPL-3.0)로 만들었고, 배포용 zip 안에 별도 파일로 들어 있습니다. 한컴오피스 한/글은 포함하지 않습니다.

## 우리 팀에 도입·교육이 필요하면

에이전엘은 기업·기관 AI 교육과 AX 업무 도구 구축을 합니다. 이 도구를 팀 업무에 맞게 적용하거나 사용 교육이 필요하면 → [에이전엘 견적 요청](https://agenaile.com/?utm_source=github&utm_medium=readme&utm_campaign=tools&utm_content=hwp-batch#quote)
