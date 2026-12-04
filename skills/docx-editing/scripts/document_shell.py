#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""document_shell -- 장르의 «골격». 부품(문단·표·렌더) 위에 한 층 더.

    from docx_kit import manuscript_shell, brief_shell

왜 있나 (2026-08-25 실측)
────────────────────────
docx 를 만드는 스크립트가 64개인데 kit(부품)을 쓰는 것은 11개였다. 나머지 53개 중
**51개가 「굵게 처리」를 다시 짰다** -- kit 에 있는데도. 부품을 모은 것만으로는
안 멈춘 것이다.

이유는 부품이 모자라서가 아니라 **골격을 아무도 안 줬기 때문**이다. 「원고 totale」
하나를 짜려면 표지·쪽나눔·절 조립·표 번호·그림 캡션·게이트를 매번 새로 엮어야 했고,
그 과정에서 부품까지 다시 짜게 된다. 실측: 같은 골격의 totale 빌더가 **7개**
(254~741줄)로 흩어져 있었다.

여기 있는 것은 그 골격 둘이다 -- 각각 여러 빌더에서 «반복된 것»만 추렸다.

⚠️⚠️ **골격은 문장을 만들지 않는다.** 산문은 사람이 쓰고 골격은 배치·번호·게이트만
   맡는다. 그래야 재분석 뒤에 숫자만 따라오고 서사는 사람이 책임진다.

골격이 없는 장르 (정부·감독자 보고서, 수업자료)
──────────────────────────────────────────────
**측정하지 않았으므로 만들지 않았다.** 부품으로 짓는다. 같은 골격이 «셋 이상»
반복되는 것이 확인되면 그때 여기로 올린다 -- 그것이 이 파일이 생긴 근거다.
"""
import glob as _glob
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Mm, Pt

from manuscript_table import add_journal_table
from md_to_docx import render_markdown

__all__ = ["manuscript_shell", "brief_shell", "fill_values", "GateError"]

# ⚠️ [a-zA-Z0-9_]로 좁히지 말 것 -- 한글 키({{미검증_수}})가 조용히 통과해 그대로
#    원고에 인쇄된다. 게이트가 막으라는 바로 그 실패다(2026-08-25 셀프테스트가 잡음).
PLACEHOLDER = re.compile(r"\{\{\s*([^{}\n]+?)\s*\}\}")
REF_MARK = re.compile(r"\[REF:\s*([^\]]+)\]")
## 표 «셀»은 마크다운으로 렌더되지 않는다 -- 별표가 글자로 남는다(2026-09-03 실측)
MD_IN_CELL = re.compile(r"\*\*[^*\n]+\*\*")
## 이중꺾쇠는 «작업노트» 표기다 -- 산출물에 새어 나오면 감사가 잡는다.
## 노트에서는 정당하므로 습관이 옮겨붙는다. 그래서 조립하는 자리에서 막는다.
GUILLEMET = re.compile(r"[\u00ab\u00bb]")


class GateError(RuntimeError):
    """게이트가 막았다. 빌드를 «멈춘다» -- 경고로 흘리면 아무도 안 본다."""


# ── 숫자 게이트 ────────────────────────────────────────────────────────────
def fill_values(text, values, where=""):
    """{{키}}를 values로 치환한다. 하나라도 못 채우면 GateError.

    ⚠️ 「없으면 빈 칸으로 두기」를 만들지 말 것 -- 숫자가 빠진 원고가 조용히 나간다.
    """
    missing = []

    def sub(m):
        k = m.group(1)
        if k not in values:
            missing.append(k)
            return m.group(0)
        return str(values[k])

    out = PLACEHOLDER.sub(sub, text)
    if missing:
        raise GateError(f"치환되지 않은 자리표시자{' (' + where + ')' if where else ''}: "
                        + ", ".join(sorted(set(missing))))
    return out


def _fill_table(rows, values, where=""):
    """표 «셀»을 게이트에 태운다.

    마크다운 블록만 fill_values 를 거치던 시절, 표 셀에 남은 {{키}}가 그대로 «인쇄»됐다
    (2026-09-03 실측: 회의자료·연구요약에서 두 번). 셀은 마크다운으로 렌더되지도 않으므로
    `**굵게**`는 별표가 글자로 남는다. 둘 다 여기서 «멈춘다».
    """
    out = []
    for r in rows:
        cells = []
        for c in r:
            s = c if isinstance(c, str) else str(c)
            if values is not None:
                s = fill_values(s, values, where=where or "table cell")
            if "{{" in s:
                raise GateError(f"표 셀에 미치환 자리표시자: {s[:60]}")
            if MD_IN_CELL.search(s):
                raise GateError(
                    f"표 셀에 마크다운이 있다(셀은 렌더되지 않는다 - 글자로 남는다): {s[:60]}")
            cells.append(s)
        out.append(cells)
    return out


def _words(text):
    """[REF: ...] 표시와 자리표시자를 뺀 «본문» 단어 수."""
    text = REF_MARK.sub("", PLACEHOLDER.sub("", text))
    return len(text.split())


def _load_sections(sections, values):
    """sections: (제목, 마크다운) 목록 / .md 경로 목록 / 글롭 문자열.
    반환: [(stem, 제목 또는 None, 치환된 마크다운)]"""
    items = []
    if isinstance(sections, str):
        sections = sorted(_glob.glob(sections))
    for s in sections:
        if isinstance(s, (tuple, list)):
            title, md = s[0], s[1]
            stem = title or ""
        else:
            p = Path(s)
            stem, title, md = p.stem, None, p.read_text(encoding="utf-8")
        if values is not None:
            md = fill_values(md, values, where=stem)
        if GUILLEMET.search(md):
            bad = GUILLEMET.split(md)
            raise GateError(
                f"산출물 절에 이중꺾쇠(<< >>)가 있다 ({stem}) -- 작업노트 표기다. "
                f"근처: {md[max(0, GUILLEMET.search(md).start() - 40):][:90]!r}")
        items.append((stem, title, md))
    return items


# ── 용지 ────────────────────────────────────────────────────────────────────
# python-docx 의 내장 서식은 US Letter 다. 이 랩의 종이는 A4 이고, 같은 kit 의
# brief_builder.new_doc() 은 이미 A4 가 기본이다 -- 원고 골격만 어긋나 있었다
# (2026-09-10 실측·수정). 좌우 여백은 1 인치가 아니라 «본문 폭 6.5 인치»를 유지하도록
# 잡는다: 표는 col_widths_for 가 섹션 폭을 읽어 따라오지만, 그림은 호출부가 고정 폭
# (Inches(6.5) 등)으로 넣으므로 본문 폭이 줄면 넘친다. 종이만 바꾸고 기하는 보존한다.
PAPER_MM = {"a4": (210, 297), "letter": (215.9, 279.4), "a3": (297, 420)}
BODY_W_IN = 6.5


def set_paper(doc, paper="a4", body_width_in=BODY_W_IN, tb_margin_in=1.0):
    """모든 섹션의 용지를 정하고, 본문 폭을 body_width_in 으로 고정한다."""
    w_mm, h_mm = PAPER_MM[str(paper).lower()]
    side = (w_mm / 25.4 - body_width_in) / 2.0
    if side < 0.4:                       # 종이가 좁아 여백이 남지 않으면 본문을 줄인다
        side = 0.5
    for s in doc.sections:
        s.page_width, s.page_height = Mm(w_mm), Mm(h_mm)
        s.left_margin = s.right_margin = Inches(side)
        s.top_margin = s.bottom_margin = Inches(tb_margin_in)
    return doc


def _cap_end(s):
    """제목형 캡션(한 문장)은 끝 마침표를 뗀다. 문장이 여럿인 설명형 캡션은 남긴다 --
    떼면 앞 문장들은 마침표로 끝나고 마지막만 맨끝이 된다(T4 그림 1, 2026-10-10)."""
    s = s.rstrip()
    return s if ". " in s.rstrip(". ") else s.rstrip(". ")


# ── 골격 1: 원고 totale ────────────────────────────────────────────────────
def manuscript_shell(out, title, sections, *, authors=None, abstract=None,
                     cover=None, tables=(), figures=(), values=None,
                     word_limit=None, no_count=(), subtitle=None,
                     paper="a4",
                     table_caption="Table {i}. {caption}",
                     figure_caption="Figure {i}. {caption}",
                     typography=None, table_caption_period=None):
    """원고 totale 을 조립한다. 검토용 표지는 «쪽을 끊어» 붙으므로 투고 시 통째로 뺀다.

    배치:  [표지] → 제목·저자 → [초록] → 본문 절 → [표] → [그림]

    sections   (제목, 마크다운) 목록 · .md 경로 목록 · 글롭 문자열
    cover      검토용 표지. (제목, 마크다운) 또는 마크다운 문자열. 쪽나눔으로 분리된다
    tables     [(캡션, rows[, col_widths])] -- rows[0]이 헤더. 저널 3선표(세로줄 없음).
               ⚠️ col_widths(인치)를 주는 것이 기본이다 -- 안 주면 Word가 자동배분해
               라벨 열이 두 줄로 접히고 숫자 열이 반쯤 비운다
    figures    [(캡션, 이미지경로, 폭인치)] -- 폭 생략 시 6.0
    table_caption / figure_caption
               캡션 서식. 국문 원고는 "[표 {i}] {caption}" / "[그림 {i}] {caption}".
               본문 인용 표기와 «같은 말»이어야 감사가 고아로 잡지 않는다
    values     {{키}} 사전. 주면 미치환 시 «멈춘다»
    word_limit 본문 단어 상한. 넘으면 «멈춘다»
    no_count   본문 단어에 세지 않을 절의 stem 들(선언·감사·참고문헌 등)
    typography None 이면 Word 기본 스타일 그대로(제목이 «파란» Heading). 투고 원고는
               typography={} (Times New Roman 11) 또는 {"font": "...", "size": 10} 을 준다 —
               md_to_docx.manuscript_typography 를 본문 렌더 «전에» 건다(2026-10-14 jpmph: 파란 제목이
               렌더에서야 보여 빌더마다 사후 polish() 를 짰다). ⚠ 기본값을 바꾸지 않은 이유: 이 골격을 쓰는
               빌더가 열 곳이 넘고, KHP 는 이 docx 를 다시 hwpx 로 옮긴다 — 공용 골격의 기본값 변경은
               하류 배치를 조용히 깨뜨린다(2026-10-12 pageBreakBefore 사고).

    table_caption_period
               None(기본)이면 한 문장 표 제목의 끝 마침표를 뗀다(_cap_end, 지금까지의 동작). True 를 주면 표 제목을
               마침표로 끝낸다 — 목표 저널의 게재본이 그렇게 찍을 때(CCLM 60/60, Resuscitation 97%; 프로필
               agent/tools/journal_profiles/<저널>.json 의 table_caption_period). 2026-11-05 labmed: 골격이 뗀 마침표를
               두 빌더가 사후에 다시 붙였고, 그 전까지는 아무 검사도 이 어긋남을 못 봤다(audit_journal_norms_v4 가 본다).

    반환: {"body_words", "per_section", "refs", "path"} -- 보고는 호출자가 한다.
    """
    items = _load_sections(sections, values)
    if abstract is not None and values is not None:
        abstract = fill_values(abstract, values, where="abstract")
    if isinstance(cover, (tuple, list)):
        cover = cover[1]
    if cover is not None and values is not None:
        cover = fill_values(cover, values, where="cover")

    per_section, refs, body_words = {}, [], 0
    for stem, _t, md in items:
        n = _words(md)
        per_section[stem] = n
        if stem not in no_count:
            body_words += n
        refs += [(stem, r) for r in REF_MARK.findall(md)]

    if word_limit and body_words > word_limit:
        raise GateError(f"본문이 {body_words - word_limit}단어 초과 "
                        f"({body_words}/{word_limit}). 절별: {per_section}")

    doc = set_paper(Document(), paper)
    if typography is not None:
        from md_to_docx import manuscript_typography
        manuscript_typography(doc, **typography)

    if cover:
        render_markdown(doc, cover)
        doc.add_page_break()

    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h.add_run(title)
    r.bold = True
    r.font.size = Pt(14)
    for line, size, italic in ((authors, 11, False), (subtitle, 9, True)):
        if line:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rr = p.add_run(line)
            rr.font.size = Pt(size)
            rr.italic = italic

    if abstract:
        doc.add_paragraph()
        render_markdown(doc, abstract)
        doc.add_page_break()

    for i, (_stem, sec_title, md) in enumerate(items):
        if sec_title:
            doc.add_heading(sec_title, level=1)
        render_markdown(doc, md)

    if tables:
        doc.add_page_break()
        for i, tb in enumerate(tables, 1):
            caption, rows = tb[0], tb[1]
            widths = tb[2] if len(tb) > 2 else None
            rows = _fill_table(rows, values, where=f"Table {i}")
            cap = doc.add_paragraph()                      # 제목은 표 «위» (저널 관습)
            _cap = (_cap_end(table_caption.format(i=i, caption=caption))
                    if caption else table_caption.format(i=i, caption="").rstrip(". "))
            if caption and table_caption_period is True and not _cap.endswith("."):
                _cap += "."
            cr = cap.add_run(_cap)
            cr.bold = True
            cr.font.size = Pt(10)
            cap.paragraph_format.keep_with_next = True     # 제목이 표와 떨어지지 않게
            add_journal_table(doc, rows, col_widths=widths)
            ## 넷째 원소 = 표 주석(약어·추정 방법·분모). 표를 «떼어 읽는» 독자용이라 표 «아래» 9pt.
            ## (2026-09-16 KHP T4 심사 감사: 「Eff. N·BW·RD 를 해독할 수 없다」·편의보정 CI 가 점추정치
            ## 중심이 아닌 것을 오식으로 읽는다 -- 주석 한 줄이 그 둘을 막는다)
            note = tb[3] if len(tb) > 3 else None
            if note:
                if values is not None:
                    note = fill_values(note, values, where=f"Table {i} note")
                npara = doc.add_paragraph()
                nrun = npara.add_run(note)
                nrun.font.size = Pt(9)
            doc.add_paragraph()

    if figures:
        doc.add_page_break()
        for i, fig in enumerate(figures, 1):
            path, caption = fig[1], fig[0]
            width = fig[2] if len(fig) > 2 else 6.0
            doc.add_picture(str(path), width=Inches(width))
            pic = doc.paragraphs[-1]
            pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pic.paragraph_format.keep_with_next = True     # 캡션이 다른 그림에 붙지 않게
            cap = doc.add_paragraph()
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cr = cap.add_run(_cap_end(figure_caption.format(i=i, caption=caption))
                             if caption else figure_caption.format(i=i, caption="").rstrip(". "))
            cr.font.size = Pt(9)

    _breaks_to_page_break_before(doc)               # 빈 쪽 방지 (2026-10-12)
    _add_page_numbers(doc)                          # 필수 — 원고도 예외 없음 (2026-09-03)
    _clean_props(doc)

    Path(out).parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    if values is not None:
        _report_key_diff(out, sections)
    return {"body_words": body_words, "per_section": per_section,
            "refs": refs, "path": str(out)}


def _report_key_diff(out, sections):
    """본문 절이 쓰는 {{키}} 를 직전 빌드와 비교해 추가·삭제를 찍는다(게이트 아님).
    문장을 고친 뒤 «새 수치를 들였는가 / 무엇이 빠졌는가»를 한 줄로 보게 한다 --
    수치 대조는 «있는 숫자가 맞나»만 보고, 숫자가 사라진 것은 말하지 않는다.
    스냅숏: <out 폴더>/_build/<out stem>.keys.json (2026-10-10 T4, 손 스크립트로 하던 확인)."""
    import json
    raw = _load_sections(sections, None)
    now = {stem: sorted(set(PLACEHOLDER.findall(md))) for stem, _t, md in raw}
    snap = Path(out).parent / "_build" / (Path(out).stem + ".keys.json")
    if snap.exists():
        prev = json.loads(snap.read_text(encoding="utf-8"))
        a = sorted(set().union(*map(set, now.values())) - set().union(*map(set, prev.values())))
        d = sorted(set().union(*map(set, prev.values())) - set().union(*map(set, now.values())))
        moved = sorted(k for st in now for k in set(now[st]) - set(prev.get(st, []))
                       if k not in a)
        if a or d or moved:
            print(f"키 변화(직전 빌드 대비): 추가 {a or '없음'} | 삭제 {d or '없음'}"
                  + (f" | 절 이동 {moved}" if moved else ""))
        else:
            print("키 변화(직전 빌드 대비): 없음")
    snap.parent.mkdir(exist_ok=True)
    snap.write_text(json.dumps(now, ensure_ascii=False, indent=1), encoding="utf-8")


def _breaks_to_page_break_before(doc):
    """`add_page_break()` 가 만든 «쪽나눔만 든 빈 문단»을 다음 문단의 `pageBreakBefore` 로 바꾼다.

    왜 (2026-10-10 labmed 렌더, 2026-10-12 재현): 앞 블록이 쪽 바닥 근처에서 끝나면 그 빈 문단
    (과 바로 앞의 빈 간격 문단)이 혼자 다음 쪽으로 넘어가고, 그 «뒤»에서 다시 쪽이 끊겨 **빈 쪽**이
    생긴다. pageBreakBefore 는 «다음 내용이 새 쪽에서 시작한다»만 말하므로 빈 쪽을 만들 수 없다.
    다음 요소가 표면 문단 속성을 못 다니 그때는 원래 쪽나눔 문단을 둔다. 반환: 바꾼 수.

    ⚠ 하류 주의: 이 docx 를 한글로 hwpx 로 바꾸면 pageBreakBefore 가 «문단 스타일(paraPr)»에 실린다. 그 스타일을
    복사해 새 스타일을 만드는 hwpx 빌더는 복사본에서 pageBreakBefore 를 꺼야 한다(2026-10-12 T4: 캡션 스타일이
    물려받아 표마다 한 쪽, 그림 캡션은 다음 쪽 -- `hwpx-editing` SKILL 1단계).
    """
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    body = doc.element.body
    txt = lambda el: "".join(t.text or "" for t in el.iter(qn("w:t")))
    is_break = lambda el: el.tag == qn("w:p") and el.xml.count('w:type="page"') == 1 and not txt(el)
    n = 0
    for el in [e for e in body if is_break(e)]:
        nxt = el.getnext()
        if nxt is None or nxt.tag != qn("w:p"):
            continue
        prev = el.getprevious()
        if (prev is not None and prev.tag == qn("w:p") and not txt(prev)
                and prev.find(".//" + qn("w:drawing")) is None and 'w:type="page"' not in prev.xml
                and prev.find(".//" + qn("w:sectPr")) is None):
            body.remove(prev)                         # 쪽 끝에 남는 빈 간격 문단
        body.remove(el)
        ppr = nxt.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            nxt.insert(0, ppr)
        if ppr.find(qn("w:pageBreakBefore")) is None:
            pos = sum(1 for c in ppr if c.tag in (qn("w:pStyle"), qn("w:keepNext"), qn("w:keepLines")))
            ppr.insert(pos, OxmlElement("w:pageBreakBefore"))   # 스키마 순서: pStyle·keepNext·keepLines 뒤
        n += 1
    return n


def _add_page_numbers(doc):
    """모든 쪽 하단 중앙 «쪽 / 전체» 번호. 브리프·연구요약 필수 규칙(2026-09-03 사용자 지시 —
    인쇄·손편집 유통이 기본이라 쪽 번호 없는 다쪽 문서는 회의에서 참조가 안 된다).
    2026-09-22 «모든 워드 산출물»로 넓어져 본체는 md_to_docx.add_page_numbers 로 옮겼다
    (`manuscript_typography` 가 부른다). 두 번 불려도 한 번만 넣는다."""
    from md_to_docx import add_page_numbers
    add_page_numbers(doc)


# ── 골격 2: 국문 브리프·사례보고서 ─────────────────────────────────────────
def brief_shell(out, title, blocks, *, subtitle=None, values=None, footer=None,
                paper="a4"):
    """국문 브리프. 격자·색 헤더가 «의도된» 디자인인 장르다(저널 표를 쓰지 않는다).

    blocks: 순서대로 배치할 목록. 각 항목은
        ("h", "절 제목")            소제목
        ("md", "마크다운")          산문
        ("table", 캡션, rows)       격자표. rows[0]이 헤더 (저널 표와 같은 모양으로 준다)
        ("fig", 캡션, 경로[, 폭])   그림 + 캡션
        ("break", None)             쪽나눔
    """
    from brief_builder import data_table                    # 순환 import 회피

    doc = set_paper(Document(), paper)
    p = doc.add_paragraph()
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(16)
    if subtitle:
        sp = doc.add_paragraph()
        sr = sp.add_run(subtitle)
        sr.font.size = Pt(9)
        sr.italic = True
    doc.add_paragraph()

    for b in blocks:
        kind = b[0]
        if kind == "break":
            doc.add_page_break()
        elif kind == "h":
            doc.add_heading(b[1], level=1)
        elif kind == "md":
            md = b[1]
            if values is not None:
                md = fill_values(md, values, where="brief")
            render_markdown(doc, md)
        elif kind == "table":
            if b[1]:
                cap = doc.add_paragraph()
                cr = cap.add_run(b[1])
                cr.bold = True
                cr.font.size = Pt(10)
                cap.paragraph_format.keep_with_next = True
            rows = _fill_table(b[2], values, where=f"표: {b[1] or ''}")
            data_table(doc, rows[0], rows[1:])             # rows[0] = 헤더
            doc.add_paragraph()
        elif kind == "fig":
            width = b[3] if len(b) > 3 else 6.0
            doc.add_picture(str(b[2]), width=Inches(width))
            pic = doc.paragraphs[-1]
            pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pic.paragraph_format.keep_with_next = True
            if b[1]:
                cap = doc.add_paragraph()
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cr = cap.add_run(b[1])
                cr.font.size = Pt(9)
        else:
            raise ValueError(f"모르는 블록 종류: {kind}")

    if footer:
        doc.add_paragraph()
        fp = doc.add_paragraph()
        fr = fp.add_run(footer)
        fr.font.size = Pt(8)
        fr.italic = True

    _breaks_to_page_break_before(doc)               # 빈 쪽 방지 (2026-10-12)
    _add_page_numbers(doc)                          # 필수 — 끄는 옵션을 두지 않는다
    _clean_props(doc)

    Path(out).parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return {"path": str(out)}


def _clean_props(doc):
    """python-docx 기본 템플릿의 creator='python-docx' · description='generated by python-docx' 를 지운다.
    audit_doc_properties 가 «도구 이름이 속성에 남았다»로 실패시키는 자리다(2026-10-01, 두 골격 모두 해당했다)."""
    cp = doc.core_properties
    cp.author = ""
    cp.comments = ""
    cp.last_modified_by = ""
