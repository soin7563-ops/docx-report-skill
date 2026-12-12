# docx-report: 규칙대로 쓰는 Word 보고서 스킬

Claude Code에서 쓰는 보고서 작성 스킬입니다. 텍스트 원고를 쓰면 정해진 작성·디자인 규칙에 맞는 Word(DOCX) 보고서를 만들고, Word로 목차와 쪽 번호를 채운 다음, 규칙을 지켰는지 자동으로 검사합니다.

이 스킬로 만든 보고서 예시는 [`examples/output/편의점_상비약_고르기.docx`](examples/output/편의점_상비약_고르기.docx)입니다. 같은 내용의 PDF는 [`.pdf`](examples/output/편의점_상비약_고르기.pdf)로 볼 수 있습니다.

## 규칙

| 규칙 | 내용 | 검사 방법 |
|---|---|---|
| R1 출처 링크 | 출처는 클릭할 수 있는 링크로 달고, 끝에 참고문헌을 자동으로 모은다. 링크가 실제로 열리는지도 확인한다. | 통과/실패 |
| R2 쪽 번호·머리글 | 표지에는 넣지 않는다. 본문은 아래 가운데에 `- 1 -`, 위 오른쪽에 보고서 제목을 넣는다. | 통과/실패, PDF로도 확인 |
| R3 표지·목차 | 1쪽은 표지(제목·부제목·작성자·날짜), 2쪽은 클릭하면 이동하는 자동 목차다. | 통과/실패, PDF로도 확인 |
| R4 표·그림 번호 | 표는 위에 `표 1.`, 그림은 아래에 `그림 1.`을 단다. 표 머리글은 음영을 넣고, 다음 쪽에서도 반복한다. | 통과/실패 |
| R5 서식 | A4, 여백 2.5cm, 맑은 고딕 10.5pt, 줄 간격 1.4를 쓴다. | 통과/실패 |
| R6 읽기 쉬운 글 | 결론을 먼저 쓴다. 100자 넘는 문장과 400자 넘는 문단은 나눈다. 쉬운 내용에서 전문적인 내용 순서로 쓴다. | 경고 |

자세한 규칙은 [`references/rules.md`](references/rules.md)에, 원고 쓰는 법은 [`references/input-format.md`](references/input-format.md)에 있습니다.

## 설치

준비물은 다음과 같습니다.

- Python 3.10 이상
- 목차·쪽 번호 갱신(`finalize.py`)용 Windows와 Microsoft Word

```powershell
# 1) 받기
git clone https://github.com/soin7563-ops/docx-report-skill.git
cd docx-report-skill
python -m pip install -r requirements.txt

# 2) Claude Code 개인 스킬 폴더에 연결 (Windows PowerShell)
New-Item -ItemType Junction -Path "$HOME\.claude\skills\docx-report" -Target (Get-Location)

# 3) (선택) 설치 확인: Word 없이 도는 테스트
python tests/test_build.py
```

macOS·Linux에서는 `git clone https://github.com/soin7563-ops/docx-report-skill.git ~/.claude/skills/docx-report`로 받으면 됩니다.

Word가 없으면 `finalize.py`를 쓸 수 없습니다. 이때는 만든 문서를 Word로 열고 '필드를 업데이트할까요?' 창에서 '예'를 누르면 목차와 쪽 번호가 채워집니다. 다만 `finalize.py`가 하는 정리(다시 열 때 묻는 창 없애기, 문서 정보의 '마지막으로 수정한 사람'을 작성자로 맞추기)는 되지 않습니다. 예시 그림을 다시 그리는 `make_figures.py`는 Windows 글꼴(맑은 고딕)을 씁니다.

## 사용법

Claude Code에서 `/docx-report`를 입력하거나 "규칙대로 보고서 써 줘"처럼 부탁하면, 에이전트가 [`SKILL.md`](SKILL.md)의 순서대로 일합니다.

1. 주제 확인
2. 출처 확인
3. 원고 작성
4. 만들기
5. 마무리
6. 검사
7. 눈으로 확인

스크립트를 직접 쓸 수도 있습니다.

```powershell
python scripts/build_report.py 원고.md 보고서.docx            # 원고 → DOCX
python scripts/finalize.py 보고서.docx --pdf 보고서.pdf       # Word로 목차·쪽 번호 갱신, PDF 만들기
python scripts/check_report.py 보고서.docx --pdf 보고서.pdf --check-urls   # 규칙 검사
```

원고 예시는 짧은 [`examples/sample.md`](examples/sample.md)와 실제 보고서 원고 [`examples/otc-report/report.md`](examples/otc-report/report.md)가 있습니다.

## 폴더 구성

```
SKILL.md                    스킬 본체(작업 순서와 규칙 요약)
references/rules.md         작성·디자인 규칙 R1~R6
references/input-format.md  원고 형식
scripts/build_report.py     원고 → DOCX
scripts/finalize.py         Word로 목차·쪽 번호·표/그림 번호 갱신, PDF 만들기
scripts/check_report.py     규칙 검사(DOCX 구조 + 실제 PDF 쪽)
tests/test_build.py         원고 해석·정리 기능 테스트(Word 불필요)
examples/sample.md          짧은 원고 예시
examples/otc-report/        예시 보고서 원고, 그림, 그림 만드는 스크립트
examples/output/            예시 보고서 결과(DOCX, PDF)
```

## 예시 보고서: 편의점 상비약 고르기

늦은 밤 약국이 문을 닫았을 때 편의점에서 살 수 있는 상비약 가운데 증상에 맞는 약을 고르도록 돕는 보고서입니다. 앞부분은 쉬운 안내(증상별로 고르기)이고, 뒷부분은 전문적인 내용(성분, PubChem 특성, 안전성)입니다.

- 출처는 공식 원문만 썼습니다. 법령·고시는 국가법령정보센터, 제품 허가정보는 식약처 의약품안전나라, 화합물 특성은 PubChem에서 가져왔습니다.
- 출처는 모두 2026년 12월 12일에 조회했습니다.
- 고시에 실린 13개 품목 가운데 2개(어린이용타이레놀정80밀리그람, 타이레놀정160밀리그람)는 지금 유효한 허가가 없습니다. 보고서는 이 사실을 표 2에 밝혔습니다.
- 보고서는 허가사항을 옮겨 정리한 안내서이며, 의사·약사의 진료와 상담을 대신하지 않습니다.

## 만들면서 검사가 잡아낸 것

자동 검사와 PDF 눈 확인으로 찾은 문제를 스킬에 반영했습니다.

- **표지가 2쪽으로 넘침**: 빈 줄 대신 문단 간격으로 배치를 바꾸고, PDF로 표지 쪽 수를 검사하도록 했습니다.
- **한국어 Word가 스타일 이름을 바꿈**: Word가 저장할 때 바꾸는 스타일 ID 대신 스타일 이름과 기본 스타일 표시로 찾도록 고쳤습니다.
- **법령 링크를 깨진 링크로 오판**: 국가법령정보센터는 HEAD 요청에는 404를, GET 요청에는 200을 줍니다. 그래서 HEAD가 실패하면 GET으로 다시 확인하게 했습니다. 진짜 깨진 링크(404·400·없는 주소)는 여전히 잡습니다.
- **표의 줄이 두 쪽에 걸쳐 잘리고 짧은 칸의 글자가 쪼개짐**: 줄이 잘리지 않게 하고, 칸 너비를 내용 길이에 맞춰 나눕니다. 표 머리글과 처음 세 줄은 같은 쪽에 둡니다.
- **그림 글자가 너무 작음**: 그래프를 보고서에 들어갈 실제 크기(12cm)로 그리도록 했습니다.
- **목록 앞 문장이 쪽 끝에 혼자 남음**: 목록을 소개하는 문장은 목록과 같은 쪽에 두도록 했습니다.

## 코드 검토

별도 검토 에이전트가 스크립트를 직접 돌려 보며 원고가 조용히 깨지는 경우를 찾았습니다. 고친 것은 다음과 같습니다.

- 주소 뒤 마침표가 사라짐
- 굵은 글씨 안의 링크가 링크가 되지 않음
- 괄호가 든 주소가 잘림
- 칸이 많은 표가 쪽 밖으로 넘침
- 표 제목 뒤 빈 줄이 있으면 표가 사라짐
- '2026. 12. 12.'로 시작하는 줄이 번호 목록이 됨
- 작성자 이름에 `\`가 있으면 마무리 단계가 멈춤

각 경우를 [`tests/test_build.py`](tests/test_build.py)에 테스트로 넣었습니다. 고친 부분을 하나씩 되돌린 복사본 16개로 돌려 테스트가 모두 실패로 잡는 것도 확인했습니다(돌연변이 점검).

## 사실 검증

글을 쓴 에이전트와 다른 검증용 에이전트가 원고를 원문(법령, 허가정보, PubChem)과 한 문장씩 대조했습니다.

- 숫자, 용량, 나이 제한, 허가 정보는 원문과 맞았습니다.
- 안전 안내 몇 곳이 원문보다 약하게 옮겨져 있었습니다. 원문을 다시 확인한 뒤 원문대로 고쳤습니다.
  - 타이레놀은 술을 마신 사람이 먹지 않는다는 금기가 빠져 있었습니다.
  - 감기약과 함께 먹으면 안 되는 약의 범위가 좁게 쓰여 있었습니다.
  - 해열진통제를 '3일 넘게' 먹지 않는다고 썼는데, 원문은 '3일 이상'입니다.
- 검증하면서 11개 제품이 모두 '허가'가 아니라 '신고' 품목이라는 것을 알게 되었습니다. 보고서에 이 사실을 밝혔습니다.
- 고친 뒤에 다시 한 번 독립 검증을 받았습니다.
- 문체를 보고서다운 간결한 문어체로 다듬으면서 원문을 다시 대조했습니다. 이때 어린이부루펜시럽의 복용 금지 대상(갈락토오스 불내성 등 유당 관련 유전 질환)이 빠져 있던 것을 찾아 넣었습니다. 이 문체 기준은 [`references/rules.md`](references/rules.md) R6에 규칙으로 추가했습니다.

## 만든 사람

최소빈(덕성여자대학교 AI신약학과)이 비교과 'Coding Agent CLI' 과제 4로 만들었습니다.
