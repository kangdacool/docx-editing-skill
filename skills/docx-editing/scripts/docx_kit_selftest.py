#!/usr/bin/env python3
"""docx_kit 자체시험. 절반은 «하지 않는 것»을 증명한다(연구실 규율).

    python ~/.claude/skills/docx-editing/scripts/docx_kit_selftest.py

렌더(Word COM)는 여기서 돌리지 않는다 -- Word가 없는 기기에서도 나머지를 검사할 수
있어야 하고, 렌더는 `docx_kit.py <파일>`로 사람이 확인한다. 대신 «DispatchEx를 쓰는가»를
소스에서 검사한다: 그 한 글자가 2026-08-25 사고의 전부였다.
"""
import re
import sys
from pathlib import Path

# 콘솔이 cp949면 «»·한글이 인쇄되다 죽는다 -- 검사 «내용»과 무관한 실패다.
for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from docx import Document                                    # noqa: E402
from docx_kit import add_journal_table, render_markdown      # noqa: E402

fails = []


def check(name, ok, detail=""):
    print(f"  [{'OK  ' if ok else '실패'}] {name}" + (f"  -- {detail}" if not ok else ""))
    if not ok:
        fails.append(name)


print("=== render_markdown ===")
doc = Document()
render_markdown(doc, "# 제목\n\n손으로 줄바꿈한\n산문이 **굵게**를\n걸쳐 있다.\n\n둘째 문단.\n")
texts = [p.text for p in doc.paragraphs if p.text.strip()]

# ── 해야 하는 것 ──────────────────────────────────────────────────────────
check("하드랩 산문을 한 문단으로 합친다",
      any("손으로 줄바꿈한 산문이 굵게를 걸쳐 있다." == t for t in texts),
      f"실제: {texts}")
check("문단을 빈 줄로 가른다", "둘째 문단." in texts, f"실제: {texts}")
check("제목을 heading으로", any(p.style.name.startswith("Heading")
                             for p in doc.paragraphs if p.text == "제목"))
_runs = [r for p in doc.paragraphs for r in p.runs]
check("**굵게**를 굵은 run으로", any(r.bold and "굵게" in r.text for r in _runs))

# ── «하지 않아야» 하는 것 ─────────────────────────────────────────────────
check("별표를 글자로 남기지 «않는다»", not any("**" in t for t in texts),
      f"실제: {texts}")
check("줄마다 문단을 만들지 «않는다»", len(texts) == 3,
      f"문단 {len(texts)}개 -- 줄 단위로 쪼개면 5개가 된다")

print("\n=== add_journal_table ===")
doc2 = Document()
t = add_journal_table(doc2, [["항목", "값"], ["가", "1"], ["나", "2"]],
                      col_widths=[2.0, 1.0], font_size=9)
check("표가 붙는다", len(doc2.tables) == 1)
check("행 수가 맞는다", len(t.rows) == 3, f"실제 {len(t.rows)}")
_borders = t._tbl.xml
check("세로줄을 «넣지 않는다»(저널 관습)",
      'w:val="single"' not in _borders.split("insideV")[1][:200]
      if "insideV" in _borders else True)

print("\n=== significance_notation ===")
from manuscript_table import significance_notation             # noqa: E402

_all_starred = [["노출", "HR"],
                ["가", "1.63 (1.44-1.85) ***"],
                ["나", "1.73 (1.41-2.11) ***"]]
_rows, _legend = significance_notation(_all_starred)
check("전부 같은 수준이면 별표를 떼고 한 문장으로",
      "***" not in " ".join(c for r in _rows for c in r) and _legend == "All estimates p<0.001.",
      f"실제 legend={_legend!r}")

# 회귀(2026-08-29): 유의하지 않은 추정치가 섞이면 «전부»라고 말하면 안 된다.
_mixed = [["사인", "HR"],
          ["심혈관", "1.91 (1.49-2.45) ***"],
          ["암", "1.20 (0.95-1.53)"]]
_rows, _legend = significance_notation(_mixed)
check("귀무 추정치가 섞이면 «전부»라고 «말하지 않는다»",
      _legend == "*** p<0.001." and "***" in " ".join(c for r in _rows for c in r),
      f"실제 legend={_legend!r} -- 1.00을 걸친 CI 밑에 'All estimates'가 붙으면 거짓말이다")

# N·백분율은 추정치가 아니므로 별표를 뗄지 말지를 결정해서는 안 된다.
_with_counts = [["변수", "N", "HR"],
                ["가", "18,952", "1.63 (1.44-1.85) ***"],
                ["나", "5,855", "1.73 (1.41-2.11) ***"]]
_rows, _legend = significance_notation(_with_counts)
check("N 열이 판정을 바꾸지 «않는다»", _legend == "All estimates p<0.001.",
      f"실제 legend={_legend!r}")

print("\n=== 골격 (manuscript_shell / brief_shell) ===")
import tempfile                                            # noqa: E402
from docx_kit import GateError, brief_shell, manuscript_shell  # noqa: E402

tmp = Path(tempfile.mkdtemp())
SEC = [("Introduction", "Depression affects {{n}} patients.\n산문이 이어진다."),
       ("Methods", "We measured **CIST**.\n\n둘째 문단.")]

res = manuscript_shell(tmp / "m.docx", "제목", SEC, values={"n": "582"},
                       abstract="OBJECTIVES: x", cover="검토용 표지",
                       tables=[("기저 특성", [["항목", "값"], ["가", "1"]], [2.0, 1.0])],
                       word_limit=100)
d = Document(tmp / "m.docx")
alltext = "\n".join(p.text for p in d.paragraphs)
check("자리표시자를 치환한다", "582" in alltext and "{{n}}" not in alltext)
check("표를 저널 표로 붙인다", len(d.tables) == 1)
check("표 제목이 표 «위»에 온다", "Table 1. 기저 특성" in alltext)
check("별표를 글자로 남기지 «않는다»", "**" not in alltext)
check("본문 단어를 센다", res["body_words"] > 0 and res["body_words"] <= 100)
_xml = d.element.body.xml
check("쪽나눔을 «빈 문단»으로 남기지 «않는다»(빈 쪽 원인)",
      'w:type="page"' not in _xml and _xml.count("w:pageBreakBefore") == 3,
      "page=%d pbb=%d" % (_xml.count('w:type="page"'), _xml.count("w:pageBreakBefore")))

try:
    manuscript_shell(tmp / "x.docx", "t", [("S", "{{없는키}}")], values={})
    check("미치환이면 «멈춘다»", False, "GateError가 안 났다")
except GateError:
    check("미치환이면 «멈춘다»", True)

try:
    manuscript_shell(tmp / "x.docx", "t", [("S", "word " * 50)], word_limit=10)
    check("단어 상한을 넘으면 «멈춘다»", False, "GateError가 안 났다")
except GateError:
    check("단어 상한을 넘으면 «멈춘다»", True)

res2 = manuscript_shell(tmp / "r.docx", "t",
                        [("S", "claim [REF: 미검증 메타분석] 뒤 문장")])
check("미검증 참고문헌을 «센다»", len(res2["refs"]) == 1, f"{res2['refs']}")
check("[REF:]를 단어 수에서 뺀다", res2["body_words"] == 3, f"{res2['body_words']}")

brief_shell(tmp / "b.docx", "브리프", [("h", "1. 개요"), ("md", "본문."),
                                       ("table", "표 1", [["a", "b"], ["1", "2"]])])
db = Document(tmp / "b.docx")
check("브리프는 격자표를 쓴다(장르가 다르다)",
      db.tables[0].style.name == "Table Grid", db.tables[0].style.name)

print("\n=== 선택적 의존성 -- 소스 검사 ===")
bb = (HERE / "brief_builder.py").read_text(encoding="utf-8")
check("Pillow를 최상단에서 import하지 «않는다»",
      not re.search(r"^from PIL import|^import PIL", bb, re.M),
      "표만 쓰려는 호출까지 죽는다. 2026-08-25 Linux CI 실패의 원인 -- "
      "Windows에는 Pillow가 있어 로컬 통과와 CI 통과가 갈렸다")

print("\n=== 렌더러 -- 소스 검사 ===")
src = (HERE / "docx_kit.py").read_text(encoding="utf-8")
check("DispatchEx를 쓴다", re.search(r"win32\.DispatchEx\(", src) is not None)
check("맨몸 Dispatch를 «쓰지 않는다»",
      re.search(r"win32\.Dispatch\(", src) is None,
      "Dispatch는 떠 있는 인스턴스에 붙어 한 번 막히면 계속 실패한다")
check("원본이 아니라 사본을 연다", "shutil.copy2" in src)

print("\n=== 용지 -- 골격이 실제로 A4 를 내는가 ===")
# 2026-09-10: python-docx 의 내장 서식은 US Letter 다. 이 랩의 «원고» 가 오래 Letter 로
# 나가고 있었는데 같은 kit 의 brief_builder 는 이미 A4 였다 -- 형제끼리 어긋나 있었고,
# 기본값이 되돌아가도 «종이에 뽑기 전까지» 아무도 모른다. 그래서 여기서 잡는다.
from docx import Document as _Doc
ds = (HERE / "document_shell.py").read_text(encoding="utf-8")
check("document_shell 이 set_paper 를 갖는다", "def set_paper(" in ds)
check("골격이 맨몸 Document() 를 «쓰지 않는다»", "doc = Document()" not in ds,
      "맨몸 Document() 는 US Letter 를 만든다")
check("두 골격 모두 paper 인자를 받는다", ds.count('paper="a4"') >= 2)
try:
    sys.path.insert(0, str(HERE))
    from document_shell import set_paper
    _s = set_paper(_Doc(), "a4").sections[0]
    _mm = lambda v: round(v / 36000)
    check("set_paper(a4) 가 210x297mm 를 만든다",
          (_mm(_s.page_width), _mm(_s.page_height)) == (210, 297),
          "실제: %sx%s mm" % (_mm(_s.page_width), _mm(_s.page_height)))
    _body = (_s.page_width - _s.left_margin - _s.right_margin) / 914400
    check("본문 폭이 6.5 인치로 유지된다", abs(_body - 6.5) < 0.01,
          "표는 섹션 폭을 읽어 따라오지만 그림은 고정 폭으로 들어간다 -- 실제 %.2f in" % _body)
except Exception as _e:
    check("set_paper 가 동작한다", False, repr(_e))

# 두 패널 표: 띠 줄의 «안쪽» P 값을 병합이 덮지 «않는다»(2026-10-02 face_mci Table 1 소득 P 0.670 사고)
_d3 = Document()
_t3 = add_journal_table(_d3, [["Characteristic", "T1", "T2", "P", "T1", "T2", "P"],
                              ["Income", "", "", "0.670", "", "", "0.250"],
                              ["  <100", "1", "2", "", "3", "4", ""]],
                        col_widths=[1.5, .8, .8, .6, .8, .8, .6])
_c3 = [c.text for c in _t3.rows[1].cells]
check("안쪽 P 열 값을 띠 줄 병합이 지우지 «않는다»", "0.670" in _c3 and "0.250" in _c3, f"실제: {_c3}")

# 간단 필드(w:fldSimple) 쪽 번호도 «있다»고 본다 — 없다고 보면 add_page_numbers 가 한 번 더 붙인다(2026-10-08)
from md_to_docx import has_page_numbers, add_page_numbers
from docx.oxml import OxmlElement
from docx.oxml.ns import qn as _qn
_d4 = Document()
_fs = OxmlElement("w:fldSimple"); _fs.set(_qn("w:instr"), " PAGE ")
_d4.sections[0].footer.paragraphs[0]._p.append(_fs)
_before = _d4.sections[0].footer._element.xml
add_page_numbers(_d4)
check("간단 필드 PAGE 를 쪽 번호로 본다", has_page_numbers(_d4))
check("간단 필드가 있으면 쪽 번호를 «또» 넣지 않는다", _d4.sections[0].footer._element.xml == _before)
check("쪽 번호가 없으면 없다고 본다", not has_page_numbers(Document()))

print()
if fails:
    print(f"★ {len(fails)}건 실패: {', '.join(fails)}")
    sys.exit(1)
print("전부 통과")
