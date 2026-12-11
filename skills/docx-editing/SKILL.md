---
name: docx-editing
description: >-
  Build, edit, and QA Word (.docx) documents with python-docx without re-inventing
  tools that already exist or breaking typesetting. Use this whenever a task involves
  a .docx file, Word / 워드 / 원고 / manuscript / 보고서 / 브리프 / 구성안 / 초록, or
  writing a builder that emits .docx. Ships its own toolbox (scripts/docx_kit.py),
  the genre→table-module rule, the render-and-look step, and points at the audit gate.
---

# docx — 만들거나 고치기 전에

형제: [[hwpx-editing]] · [[pptx-editing]]. 같은 자리에 있는 세 번째 형식이다.

**감사에는 단일 진입점(`audit.py`)이 있어서 작동한다. 제작에는 없어서 실패한다.**
2026-08-25 하루에 세 번, 「맞는 답이 이미 있는데 못 찾은」 실패가 났다 — 마크다운→docx를
다시 짜고, 렌더가 죽은 원인을 오진하고, 표를 다른 장르 모듈로 짰다.

이 파일은 **가리키기만 한다.** 내용은 도구 안에 있다.

## 1. 코드는 이 스킬 안에 있다

```python
import os, sys
sys.path.insert(0, os.path.expanduser(
    os.path.join("~", ".claude", "skills", "docx-editing", "scripts")))
from docx_kit import render_markdown, add_journal_table, brief_table, render_docx
```

⚠️ **기계 고정 경로(`D:\...`)를 쓰지 않는다.** 형제 스킬의 소비자도 `expanduser`를 쓴다. <!-- noleak -->

`scripts/` 안에 전부 있다 — `docx_kit.py`(진입점) · `document_shell.py`(골격) ·
`md_to_docx.py` · `manuscript_table.py` · `brief_builder.py`. `docx_kit.py` 머리말에
쓰는 법과 함정이 있으니 **직접 짜기 전에 그 파일을 연다.**

⚠ **표를 손질하는 함수는 `docx_kit.py`가 아니라 `manuscript_table.py`에 있다.** 이름만 알아
두면 다시 짜지 않는다 — `repeat_header_row`(쪽 넘어갈 때 머리글 반복. ⚠ 표가 아니라 «행»을
받는다) · `no_row_split` · `set_journal_borders` · `set_row_bottom_rule` · `set_cell_margins` ·
`col_widths_for` · `add_journal_table`. **2026-09-08 에 `repeat_header_row` 가 없는 줄 알고
다시 짰고, 2026-09-09 에는 `col_widths_for` 를 못 보고 열 폭 계산을 절반쯤 다시 짰다**(이
목록에 있었는데도) — 아래 내력의 2026-08-25 와 같은 실수가 반복된다.
진입점만 가리키는 포인터로는 «다른 파일에 있는» 함수를 못 찾는다.

⚠ **표 열 폭은 widths 를 안 줘도 «내용 비례»가 기본값이다**(2026-09-09 — "표 width 는 내가
맨날 하는 말"이라는 사용자 반복 지적의 코드화). 저널 표 = `col_widths_for`(영문·문자수),
국문·격자 표 = `col_widths.content_col_widths`(CJK 표시폭·균등 유지 판정). 장르가 달라
**합치지 말 것** — 판정 근거는 `scripts/col_widths.py` 머리말.

⚠ **이미 있는 표를 «낮게» 다시 짤 때는 `scripts/min_height_widths.py`** — 글꼴 폭으로 칸마다 줄 수를
재서 «표 높이 최소 · 토큰 중간 끊김 0» 폭을 고른다(여러 표 공통 폭·열 고정 가능). 사람이 높이를 줄이려고
폭을 손으로 좁히다 「번/호」를 끊은 데서 나왔다(2026-09-15). 적용 전 `--probe` 줄 수를 렌더와 두세 칸 맞춘다.

⭐ **수식은 ASCII(「sum(w_k r_k)」)로 쓰지 말고 `scripts/docx_math.py`** — 소스에 `$...$` LaTeX, 렌더 전 `protect()`, 저장 전 `apply_math()` 로
Word 수식 개체(OMML)가 된다(Office 의 MML2OMML.XSL, `pip install latex2mathml`). 연구자 2026-10-15: 「워드 전체에 수식 쓰면 안돼? 너무 보기 불편해」.

⭐ **공저자·심사자가 «빌드된 docx»를 변경추적으로 고쳐 보내면 `scripts/apply_tracked_changes.py`** — 원고 소스(`sections/*.md` + `{{키}}` 수치 사전)에
되옮긴다. 문단을 렌더해 원문과 맞추고, 확정문의 렌더값을 `{{키}}`로 되돌린 뒤 다시 렌더해 글자 대조(불일치는 적용하지 않고 보고). 캡션·주석·라벨은
「대응 없음」으로 나오니 빌더에서 손으로. 메모는 `korean-prose/scripts/review_pairs.py` 가 `comments.tsv` 로 뽑는다. 2026-10-14 KHP 51/51 문단, 손으로 옮겼으면 하루였다.

⭐ **반대로 «남(책임연구자)이 쥔 docx»에 내 제안을 «변경추적으로 얹을» 때는 `scripts/tracked_edit.py`** —
`add_tracked_insertion`(문단 끝 삽입)·`add_tracked_deletion`(한 run 안 삭제)·`add_tracked_paragraph`(새 문단 — 문단기호까지 삽입표시),
저장 뒤 `assert_reject_equals_original`(안전 불변식: 전부 거절=원본, 조용한 편집 0)·`assert_accept_equals_delta`(의도한 추가/삭제 확인).
XML 함정(delText·문단기호 삽입표시)을 손으로 짜다 2회 재발(2026-09-11·2026-11-06)해서 묶었다. 자체검사 `tracked_edit_selftest.py`.

> *(내력)* 2026-08-25까지 이 코드는 스킬 밖의 공용 도구 폴더에 있었다. 형제(hwpx·pptx)와 달랐고, 그래서
> 못 찾아 다시 짰다. 옛 경로에는 **얇은 shim만** 남아 있다(기존 import 보호용) —
> 새 코드는 위 경로로 직접 가져온다.

## 2. 장르가 골격과 표를 정한다 — 틀리면 문서 전체를 다시 짠다

**먼저 이 표에서 자기 장르를 찾는다.** 골격이 있으면 골격부터 부른다.

| 장르 | 골격 | 표 |
|---|---|---|
| 저널 투고 원고 (totale) | **`manuscript_shell`** | `add_journal_table` |
| 연구요약·브리프·사례보고서 | **`brief_shell`** | `brief_table` |
| 전시물 구성안 (표·그림만) | — (부품) | `add_journal_table` |
| 정부·감독자 보고서 | — (부품) | `brief_table` |
| 수업자료·문항·케이스 | — (부품) | 장르별 |
| **학회 초록** | **`manuscript_typography` → `render_markdown`** | — |
| 공부문서·가이드 (자유서식) | `render_markdown` 자체가 골격 | — |

⚠️ **학회 초록은 «원고처럼» 낸다 — 흑백, 한 서체, 군더더기 여백 없음.**
`render_markdown` 은 Word 기본 Heading 스타일을 쓰는데 그것은 **파란 산세리프**다. 그래서
`manuscript_typography(doc)` 를 **`render_markdown` 앞에** 부른다(2026-09-03 사용자 지시:
*"학회용 초록파일 작성은 원고처럼 작성해. 앞으로도."*). Heading 은 글꼴을 «테마»로 참조하므로
그 함수가 테마 속성을 먼저 지운다 — 안 지우면 본문만 바뀌고 제목은 산세리프로 남는다.
⛔ 접수 절차·분량 규정 같은 «작업 메모»를 초록 파일 표면에 남기지 않는다. 그대로 첨부돼 나간다.

⭐ **모든 .docx 산출물에 쪽 번호가 있어야 한다**(2026-09-22 사용자 지시: *"모든 워드 산출물에
넣어둬"* — 인쇄한 읽기가이드를 교재 옆에 두고 읽는데 지금 몇 쪽인지 알 수 없었다).
`manuscript_typography()` 가 `md_to_docx.add_page_numbers()` 를 부르므로 그 경로는 자동이다.
골격(`manuscript_shell`·`brief_shell`)도 같은 함수를 쓴다. **둘 다 안 쓰는 빌더는
`add_page_numbers(doc)` 를 직접 부르고, 저장 전 `has_page_numbers(doc)` 로 확인한다.**
두 번 불려도 한 번만 들어간다.

⚠️ 「보기 좋으니까」로 고르지 않는다. **원고에 격자 표를 넣으면 저널 관습 위반이고,
브리프에 저널 표를 넣으면 밋밋해 보이는 게 아니라 정보가 덜 보인다.**

### 골격이 왜 따로 있나 — 부품만으로는 안 멈췄다

실측(2026-08-25): docx를 만드는 스크립트 **64개 중 kit을 쓴 것은 11개**였고, 직접 짠 53개 중
**51개가 「굵게 처리」를 다시 짰다** — kit에 있는데도. 부품이 모자란 게 아니라 **골격을 아무도
안 줘서** 매번 표지·쪽나눔·표번호·캡션·게이트를 처음부터 엮다가 부품까지 다시 짠 것이다.
같은 골격의 원고 totale 빌더가 **7개**(254~741줄)로 흩어져 있었다.

```python
res = manuscript_shell(
    out, TITLE, "manuscript/sections/*.md",
    cover=review_cover,          # 검토 표지 — 쪽을 끊어 붙으므로 투고 시 통째로 뺀다
    abstract=abstract_md,
    tables=[(caption, rows, widths)], figures=[(caption, path)],
    values=VALUES,               # 미치환이면 GateError로 «멈춘다»
    word_limit=5000, no_count=("06_declarations",),
)
print(res["body_words"], res["refs"])   # 보고는 호출자가 한다
```

**골격이 없는 장르는 «측정하지 않아서» 없다.** 같은 골격이 셋 이상 반복되는 것이 보이면
그때 `document_shell.py`로 올린다 — 그 파일이 생긴 근거가 그것이다.

⚠️ **골격은 문장을 만들지 않는다.** 산문은 사람이 쓰고 골격은 배치·번호·게이트만 맡는다.

## 3. 숫자는 타이핑하지 않는다

산출물 수치를 본문에 손으로 적지 않는다. 사전 + 자리표시자 + **미치환이면 멈추는 게이트**.
**행을 «고르는» 이름(모형 라벨 등)도 숫자다** — 구성이 바뀌면 값은 그대로인 채 다른 행을
읽는다. 구현 패턴은 `references/docx-conventions.md` §6.

## 4. 만들었으면 렌더해서 «눈으로» 본다

```python
render_docx("out/문서.docx", "scratch/_render")     # PNG 쪽별
```

조판 결함(글씨 축소·쪽 넘김·칸 밖으로 나간 글자·별표가 글자로 남음)은 **구조 검사로
안 잡히고 렌더에서만 보인다.** 2026-08-25에 이 단계가 6종을 잡았다.

**기존 문서를 고쳤으면 전후 서식도 본다.** `python agent/tools/docx_format_diff.py 옛판.docx 새판.docx`
서식은 run 에 붙어 있어 `p.runs[0].text = 새글` 뒤 나머지 run 을 비우면 색·굵기가 함께 사라지고, 글자 대조는 통과한다
(2026-11-05 업무분장표의 사람별 색). 문단을 통째로 덮어쓰지 말고 바꿀 글자가 든 run 만 고친다.

⭐ **마지막 쪽이 몇 줄만 넘어갔으면 한 쪽을 줄인다 — 종이가 아깝다**(2026-10-30 연구자: 「9페이지인데
3줄만 넘어가있으면, 표의 width를 조금 조절해서라도 8페이지로 조절하자」). 렌더에서 마지막 쪽이 몇 줄뿐이면
넘기기 «전에» 줄인다. 손잡이 순서: ① 표 열 폭을 내용에 맞게 다시 나눠 표 높이를 줄인다(`min_height_widths.py`)
② 문단·제목 앞뒤 간격 ③ 쪽 여백 몇 mm. ⛔ **글씨는 줄이지 않는다**(만성 편향 ①). 줄인 뒤 다시 렌더해 쪽수를 본다.

## 4½. ⛔ 넘기기 전 마지막 단계 — Word 재저장 (모든 .docx, 예외 없음)

```python
finalize_docx("out/문서.docx", author="Kang Seo")   # Word(DispatchEx)로 열어 그대로 다시 저장
```

연구자 지시(2026-10-02): 「앞으로도 word 재저장을 꼭 해라. 모든 연구 파이프라인 산출물 규칙으로」.
python-docx 로 만든 파일은 core 속성을 고쳐도 `app.xml` 에 «Microsoft Macintosh Word · 단어 수 0»과
템플릿 썸네일이 남는다 — 사람이 Word 로 만든 파일이 아니라는 지문이다. 재저장하면 사라진다.
`audit_doc_properties.py` 가 이 지문을 결함으로 잡는다. 빌더의 `doc.save()` 바로 뒤에 둔다.
실제 일은 `agent/tools/office_finalize.py` 가 한다 — .pptx·.xlsx 도 같은 함수(`finalize`)로 재저장한다.

## 5. 끝나면 감사

조판 감사는 이 스킬 «밖»에 있다 — 하나의 진입점이 장르(docx·pptx·hwpx·md)로 라우팅하고,
건너뛴 검사와 그 이유까지 보고한다. 이 환경에서는:

```bash
python agent/tools/audit.py <파일>       # 없으면 이 절은 건너뛴다
```

글자 크기·칸 폭·고아 표시물(인용되지 않은 표·그림)·본문↔표 수치 일치를 본다.
`PostToolUse` 훅이 자동으로도 돈다. **감사는 렌더 확인(§4)을 대체하지 않는다** —
서로 다른 것을 잡는다.

---

## 더 읽을 것

- **`references/docx-conventions.md`** — 저널 표 규칙, 마크다운→docx 결함 넷, 그림 크기,
  렌더 함정(`Dispatch`/`DispatchEx`), 숫자 게이트, **§8 원고 빌드 조판 스펙**(표 폰트 상수·Table 1
  패턴·빈 단락 vs `space_after`·섹션 간격·쪽번호 필드·totale 조립). *직접 조립해야 할 때 여는 문서.*
- `scripts/docx_kit.py` 머리말 — 각 함수의 쓰는 법과 그것이 막는 실패.

## 자기검사

```bash
python ~/.claude/skills/docx-editing/scripts/docx_kit_selftest.py
```

절반은 «하지 않는 것»을 증명한다 — 줄마다 문단을 만들지 않는가, 별표를 글자로 남기지
않는가, 저널 표에 세로줄을 넣지 않는가, 렌더가 `Dispatch`(맨몸)를 쓰지 않는가.
