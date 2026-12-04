#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tracked_edit — docx 에 «변경추적(tracked changes)»을 «만들어» 얹는다. apply_tracked_changes 의 반대 방향.

왜 있나. 공동연구자로서 «남(책임연구자)이 쥔 .docx»에 내 제안을 올릴 때, 깨끗이 덮어쓰지 않고
«변경추적 삽입/삭제»로 얹어야 받는 사람이 하나씩 수락·거절할 수 있다(여러 검토자의 변경이 색으로 갈린다).
이 XML 을 손으로 짜다 2회 재발했다(2026-09-11 위원회 문서 추적본, 2026-11-06 IRB 연구계획서) —
build/verify 를 매번 처음부터 유도했다. 그래서 정식 API + 자체검사로 고정한다.

변경추적 XML 의 함정 셋(2026-09-11 실측 — 어기면 python-docx 는 멀쩡히 저장하는데 Word 가 «열 때 오류»):
  1. 삭제된 글자는 `w:t` 가 아니라 `w:delText` 다(이 모듈이 처리).
  2. «문단 전체»를 삽입하면 «문단 기호»도 삽입 표시해야 한다 = `w:pPr/w:rPr/w:ins`(빈 ins). 안 하면
     「전부 거절」해도 그 문단이 안 지워진다(이 모듈의 add_tracked_paragraph 가 처리).
  3. (이 모듈은 메모를 안 쓰지만 같은 함정) `commentRangeStart/End` 와 참조 run 은 반드시 `w:p` «안»에.

핵심 안전 불변식은 **「전부 거절 = 원본」** 이다 — 네 삽입은 거절되어 사라지고 네 삭제는 되살아나,
«기존 글자를 조용히 바꾸지 않았음»이 증명된다. 저장 뒤 반드시 assert_reject_equals_original 로 확인한다.

쓰는 법:
    from docx import Document
    from tracked_edit import (add_tracked_insertion, add_tracked_deletion,
                              add_tracked_paragraph,
                              assert_reject_equals_original, assert_accept_equals_delta)
    original = Document("계획서_원본.docx")           # 비교용 (내 편집 전 상태)
    doc = Document("계획서_원본.docx")
    bg = [p for p in doc.paragraphs if "필요성을 제시한다" in p.text][0]
    add_tracked_insertion(bg, " 새 문장[7].", author="작성자")          # 문단 끝에 추적 삽입
    ref6 = [p for p in doc.paragraphs if p.text.startswith("[6]")][0]
    add_tracked_paragraph(ref6, "[7] 새 참고문헌.", author="작성자")     # 새 문단(문단기호까지 삽입표시)
    doc.save("계획서_v2.docx")
    assert_reject_equals_original("계획서_v2.docx", original)          # 안전 불변식
    assert_accept_equals_delta("계획서_v2.docx", original,
        added=(" 새 문장[7].", "[7] 새 참고문헌."))                    # 의도한 추가가 들어갔나

삭제: add_tracked_deletion(paragraph, "지울 글자") — 그 글자를 담은 «한 run» 을 찾아 앞/삭제/뒤로 쪼개
삭제분만 `w:del`(w:delText)로 감싼다. 글자가 여러 run 에 걸치면 못 찾고 ValueError(흔한 경우는 한 run).
자체검사: 같은 폴더 tracked_edit_selftest.py (빈 문서에 삽입·삭제·새 문단을 얹고 거절/수락 대조).
"""
import copy
import datetime
import difflib

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


# ───────────────────────────── 내부: 요소 빌더
def _now():
    return datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")


def _alloc_id(el):
    """문서 전체(ins·del·bookmark·comment 가 공유하는 w:id 공간)에서 안 쓰는 id 를 고른다."""
    root = el.getroottree().getroot()
    idq = qn("w:id")
    ids = [0]
    for e in root.iter():
        v = e.get(idq)
        if v is not None:
            try:
                ids.append(int(v))
            except ValueError:
                pass
    return max(ids) + 1


def _change_wrap(tag, wid, author, date):
    e = OxmlElement(tag)  # "w:ins" | "w:del"
    e.set(qn("w:id"), str(wid))
    e.set(qn("w:author"), author)
    e.set(qn("w:date"), date)
    return e


def _run(text, rpr=None, del_text=False):
    r = OxmlElement("w:r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = OxmlElement("w:delText" if del_text else "w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


# ───────────────────────────── 편집 API
def add_tracked_insertion(paragraph, text, author, date=None):
    """paragraph 의 «끝»(암묵적 문단기호 직전)에 추적 삽입 run 을 붙인다.
    서식은 그 문단의 마지막 run 의 rPr 을 복사한다(없으면 서식 없음)."""
    date = date or _now()
    wid = _alloc_id(paragraph._p)
    runs = paragraph._p.findall(qn("w:r"))
    rpr = runs[-1].find(qn("w:rPr")) if runs else None
    ins = _change_wrap("w:ins", wid, author, date)
    ins.append(_run(text, rpr))
    paragraph._p.append(ins)
    return paragraph


def add_tracked_deletion(paragraph, text, author, date=None):
    """paragraph 안에서 `text` 를 담은 «한 run» 을 찾아 그 부분만 추적 삭제한다.
    run 을 앞/삭제/뒤로 쪼개고 가운데만 w:del(w:delText)로 감싼다. 여러 run 에 걸치면 ValueError."""
    date = date or _now()
    wid = _alloc_id(paragraph._p)
    for r in paragraph.runs:
        if text in r.text:
            full = r.text
            i = full.index(text)
            before, after = full[:i], full[i + len(text):]
            rpr = r._r.find(qn("w:rPr"))
            parent = r._r.getparent()
            idx = list(parent).index(r._r)
            new_els = []
            if before:
                new_els.append(_run(before, rpr))
            delw = _change_wrap("w:del", wid, author, date)
            delw.append(_run(text, rpr, del_text=True))
            new_els.append(delw)
            if after:
                new_els.append(_run(after, rpr))
            parent.remove(r._r)
            for k, el in enumerate(new_els):
                parent.insert(idx + k, el)
            return paragraph
    raise ValueError(f"삭제할 글자를 한 run 안에서 못 찾음(여러 run 에 걸쳤을 수 있음): {text!r}")


def add_tracked_paragraph(after_paragraph, text, author, date=None, style_from=None):
    """after_paragraph «뒤»에 «완전히 추적 삽입된» 새 문단을 넣는다.
    문단기호(w:pPr/w:rPr/w:ins 빈 ins)와 run(w:ins) 둘 다 삽입 표시 → 거절하면 문단이 통째로 사라진다.
    pPr·run rPr 은 style_from(기본: after_paragraph)에서 복사한다. 새 Paragraph 를 돌려준다."""
    date = date or _now()
    style_from = style_from or after_paragraph
    base = _alloc_id(after_paragraph._p)

    new_p = OxmlElement("w:p")
    src_ppr = style_from._p.find(qn("w:pPr"))
    new_ppr = copy.deepcopy(src_ppr) if src_ppr is not None else OxmlElement("w:pPr")
    for sp in new_ppr.findall(qn("w:sectPr")):    # 구역 나누기 문단을 본뜨면 구역이 하나 더 생긴다(쪽 설정이 바뀐다)
        new_ppr.remove(sp)
    mark_rpr = new_ppr.find(qn("w:rPr"))
    if mark_rpr is None:
        mark_rpr = OxmlElement("w:rPr")
        new_ppr.append(mark_rpr)
    mark_rpr.insert(0, _change_wrap("w:ins", base, author, date))  # 빈 ins = 문단기호 삽입표시
    new_p.append(new_ppr)

    src_runs = style_from._p.findall(qn("w:r"))
    src_rpr = src_runs[0].find(qn("w:rPr")) if src_runs else None
    ins = _change_wrap("w:ins", base + 1, author, date)
    ins.append(_run(text, src_rpr))
    new_p.append(ins)

    after_paragraph._p.addnext(new_p)
    return Paragraph(new_p, after_paragraph._parent)


# ───────────────────────────── 검증
def _as_doc(doc):
    return doc if hasattr(doc, "element") else Document(doc)


def _para_texts(doc, mode):
    """mode='accept'(변경 수락 후 글자) | 'reject'(변경 거절 후 글자). 문단 텍스트 리스트."""
    d = _as_doc(doc)
    WT, WDT = qn("w:t"), qn("w:delText")
    WINS, WDEL = qn("w:ins"), qn("w:del")
    WP, WPPR, WRPR = qn("w:p"), qn("w:pPr"), qn("w:rPr")
    out = []
    for p in d.element.iter(WP):
        if mode == "reject":  # 문단기호가 삽입된 문단은 거절 시 사라진다
            ppr = p.find(WPPR)
            if ppr is not None:
                rpr = ppr.find(WRPR)
                if rpr is not None and rpr.find(WINS) is not None:
                    continue
        parts = []
        for node in p.iter():
            if node.tag == WT:
                anc = {a.tag for a in node.iterancestors()}
                in_ins, in_del = WINS in anc, WDEL in anc
                if mode == "accept" and not in_del:
                    parts.append(node.text or "")
                elif mode == "reject" and not in_ins:
                    parts.append(node.text or "")
            elif node.tag == WDT and mode == "reject":
                parts.append(node.text or "")
        t = "".join(parts).strip()
        if t:
            out.append(t)
    return out


def assert_reject_equals_original(modified, original):
    """안전 불변식: 「전부 거절(modified)」 == 「전부 거절(original)」.
    네 삽입은 거절로 사라지고 네 삭제는 되살아나므로, 기존 글자를 조용히 바꾸지 않았으면 둘이 같다.
    original 자체에 다른 검토자의 추적변경이 있어도 성립한다(양쪽 다 거절되어 같은 바탕이 된다)."""
    m = _para_texts(modified, "reject")
    o = _para_texts(original, "reject")
    if m != o:
        diff = "\n".join(difflib.unified_diff(o, m, "original(reject)", "modified(reject)", lineterm=""))
        raise AssertionError("「전부 거절」이 원본과 다르다 — 추적 안 된 조용한 편집이 있다:\n" + diff)
    return True


def assert_accept_equals_delta(modified, original, added=(), removed=(), verbose=False):
    """의도 확인: 「전부 수락(modified)」에 added 글자가 «새로» 있고 removed 글자가 «없다».
    added 는 original 에 없어야 하고, removed 는 original 에 있어야 한다(오타·헛검증 방지).
    강한 보증은 assert_reject_equals_original 이고, 이건 「원하던 추가/삭제가 들어갔나」를 본다."""
    m = "\n".join(_para_texts(modified, "accept"))
    o = "\n".join(_para_texts(original, "accept"))
    for a in added:
        if a not in m:
            raise AssertionError(f"[수락] 들어갔어야 할 글자가 없다: {a!r}")
        if a in o:
            raise AssertionError(f"[수락] 'added' 글자가 원본에 이미 있다(진짜 추가가 아님): {a!r}")
    for rem in removed:
        if rem in m:
            raise AssertionError(f"[수락] 지웠어야 할 글자가 아직 있다: {rem!r}")
        if rem not in o:
            raise AssertionError(f"[수락] 'removed' 글자가 원본에 없었다(헛검증): {rem!r}")
    if verbose:
        return "\n".join(difflib.unified_diff(
            o.split("\n"), m.split("\n"), "original(accept)", "modified(accept)", lineterm="", n=0))
    return True


if __name__ == "__main__":
    print(__doc__)
