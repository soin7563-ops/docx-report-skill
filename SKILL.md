---
name: docx-report
description: 정해진 작성·디자인 규칙(출처는 클릭할 수 있는 링크, 쪽 번호와 머리글, 표지와 자동 목차, 표·그림 번호와 제목, 사람이 읽기 쉬운 글)에 맞춰 Word(DOCX) 보고서를 만들고 규칙을 지켰는지 검사할 때 쓴다. "보고서 써 줘", "docx로 보고서 만들어 줘", "규칙대로 보고서" 같은 요청에 사용.
---

# docx-report: 규칙대로 쓰는 Word 보고서

원고(텍스트)를 쓰면 스크립트가 규칙에 맞는 DOCX를 만들고, Word로 목차·쪽 번호를 갱신한 뒤, 규칙을 지켰는지 검사한다. 규칙은 `references/rules.md`, 원고 형식은 `references/input-format.md`에 있다.

아래 명령의 `scripts/…`, `references/…`는 이 스킬 폴더(이 SKILL.md가 있는 폴더) 기준 경로다. 사용자 프로젝트 폴더에서 실행할 때는 스킬 폴더의 절대 경로를 앞에 붙인다(예: `python "<스킬 폴더>/scripts/build_report.py" 원고.md 보고서.docx`).

## 준비물

- Python 3.10 이상, `python -m pip install -r requirements.txt` (python-docx, lxml, Pillow, pymupdf, Windows에서는 pywin32, 예시 그림용 matplotlib)
- 목차·쪽 번호 갱신(`finalize.py`)은 Windows + Microsoft Word + pywin32가 필요하다.
  - Word가 없으면 문서를 Word로 열 때 뜨는 '필드를 업데이트할까요?' 창에서 '예'를 눌러 목차와 쪽 번호를 채울 수 있다.
  - 다만 이때는 `finalize.py`가 하는 정리(다시 열 때 묻는 창 없애기, 문서 정보의 '마지막으로 수정한 사람'을 작성자로 맞추기)가 일어나지 않는다.
  - LibreOffice는 이 창을 띄우지 않으므로 목차를 직접 갱신해야 한다.

## 작업 순서

1. **주제·독자 확인**: 누가 읽는지, 무엇을 알게 할지, 문서 범위를 사용자와 먼저 정한다.
2. **자료 조사와 출처 확인**
   - 공식 원문을 직접 열어 확인한 내용만 쓴다(법령·고시는 국가법령정보센터, 의약품은 식약처 의약품안전나라, 화합물은 PubChem 등).
   - 출처마다 주소를 기록하고, 확인하지 못한 내용은 쓰지 않거나 "확인하지 못함"이라고 밝힌다.
   - 의학·법률처럼 독자의 행동에 영향을 주는 내용은 원문 문장과 한 번 더 대조한다.
3. **원고 쓰기** (`references/input-format.md` 형식)
   - `references/rules.md`의 R6(사람이 읽기 쉬운 글)을 따른다: 결론 먼저, 짧은 문장, 쉬운 말 → 전문용어 풀이, 쉬운 내용 → 전문적인 내용.
   - 출처는 `[보이는 글](주소)`로 단다. 참고문헌은 자동으로 만들어진다.
   - 표 안처럼 짧게 링크를 걸 때는 `[보이는 글](주소 "참고문헌 제목")`으로 참고문헌에 들어갈 제목을 따로 준다.
   - 머리말에 `accessed: 조회 날짜`를 적어, 참고문헌에 출처를 확인한 날짜를 남긴다.
4. **만들기**
   ```
   python scripts/build_report.py 원고.md 보고서.docx
   ```
5. **마무리(Word로 목차·쪽 번호 갱신, PDF 만들기)**
   ```
   python scripts/finalize.py 보고서.docx --pdf 보고서.pdf
   ```
6. **검사**
   ```
   python scripts/check_report.py 보고서.docx --pdf 보고서.pdf --check-urls
   ```
   - 실패(FAIL)가 0이 될 때까지 원고를 고치고 4~6을 되풀이한다.
   - R6 경고(긴 문장·긴 문단)는 문장을 나눠 고친다.
7. **눈으로 확인**: PDF를 쪽마다 직접 본다. 표지가 한 쪽에 들어가는지, 목차, 표와 그림의 위치, 링크, 주의 상자, 쪽 넘김이 어색하지 않은지 확인한다. 자동 검사는 모양의 어색함을 다 잡지 못한다.
   - 그림(그래프)은 보고서에 들어갈 실제 크기(최대 12cm)로 그려야 글자가 작아지지 않는다.
   - 사실 확인은 글을 쓴 사람과 다른 검토자(별도 에이전트)가 원문과 대조한다.
8. **전달**: DOCX(제출용)와 PDF(확인용)를 함께 준다. 원본 원고는 고치지 않고 새 파일로 만든다.

## 규칙 요약 (자세히는 references/rules.md)

| 규칙 | 내용 | 검사 |
|---|---|---|
| R1 출처 링크 | 출처는 클릭할 수 있는 링크, 끝에 참고문헌 자동 정리, 링크가 열리는지 확인 | 통과/실패 |
| R2 쪽 번호·머리글 | 표지 제외, 아래 가운데 `- 1 -`, 위 오른쪽에 보고서 제목 | 통과/실패 (PDF로도) |
| R3 표지·목차 | 표지 1쪽(제목·부제목·작성자·날짜), 다음 쪽에 자동 목차 | 통과/실패 (PDF로도) |
| R4 표·그림 번호 | 표는 위에 `표 1.`, 그림은 아래에 `그림 1.`, 표 머리글 음영과 반복 | 통과/실패 |
| R5 서식 | A4, 여백 2.5cm, 맑은 고딕 10.5pt, 줄 간격 1.4 | 통과/실패 |
| R6 읽기 쉬운 글 | 결론 먼저, 100자 넘는 문장·400자 넘는 문단 나누기, 전문용어 풀이 | 경고 |

## 파일

- `scripts/build_report.py` 원고 → DOCX
- `scripts/finalize.py` Word로 목차·쪽 번호·표/그림 번호 갱신, PDF 만들기
- `scripts/check_report.py` 규칙 검사(R1~R6, `--pdf`로 실제 쪽 확인, `--check-urls`로 링크 확인)
- `tests/test_build.py` 원고 해석·정리 기능 테스트(`python tests/test_build.py`, Word 불필요). 스크립트를 고친 뒤 돌린다.
- `references/rules.md` 작성·디자인 규칙
- `references/input-format.md` 원고 형식
- `examples/sample.md` 짧은 원고 예시
- `examples/otc-report/` 실제 보고서 예시(원고 `report.md`, 그림, 그림 만드는 `make_figures.py`), 결과는 `examples/output/`
