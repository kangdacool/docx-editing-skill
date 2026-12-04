#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tracked_edit 자체검사 — 빈 문서에 삽입·삭제·새 문단을 얹고 「거절=원본 / 수락=델타」를 확인한다.

하네스 주간 점검이 이 파일을 자동으로 돌린다. 실패하면 종료코드 1.
삽입·삭제·새 문단을 만든 뒤 zip 왕복(save→reload)까지 거쳐, 실제 쓰임과 같은 경로로 검증한다.
"""
import io
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

from docx import Document
from docx.oxml.ns import qn

from tracked_edit import (
    add_tracked_deletion,
    add_tracked_insertion,
    add_tracked_paragraph,
    assert_accept_equals_delta,
    assert_reject_equals_original,
)

AUTHOR = "셀프테스트"


def _base_doc():
    d = Document()
    d.add_paragraph("첫째 문단입니다.")
    d.add_paragraph("둘째 문단에서 이 조각을 지웁니다.")
    d.add_paragraph("[1] 기존 참고문헌.")
    return d


def main():
    # 원본(비교용)과 편집 대상은 같은 바이트에서 두 벌로 연다
    buf = io.BytesIO()
    _base_doc().save(buf)

    buf.seek(0)
    original = Document(buf)

    buf.seek(0)
    mod = Document(buf)
    paras = mod.paragraphs
    add_tracked_insertion(paras[0], " 삽입된 문장.", author=AUTHOR)
    add_tracked_deletion(paras[1], "이 조각을 ", author=AUTHOR)
    add_tracked_paragraph(paras[2], "[2] 새 참고문헌.", author=AUTHOR)

    # 실제 쓰임과 같게 zip 왕복
    buf2 = io.BytesIO()
    mod.save(buf2)
    buf2.seek(0)
    modified = Document(buf2)

    # 1) 안전 불변식: 전부 거절 = 원본
    assert_reject_equals_original(modified, original)

    # 2) 의도 확인: 전부 수락 = 원본 + 내가 더한 것 - 내가 지운 것
    assert_accept_equals_delta(
        modified, original,
        added=(" 삽입된 문장.", "[2] 새 참고문헌."),
        removed=("이 조각을 ",),
    )

    # 3) 음성 통제: 안 한 삭제를 지웠다고 주장하면 잡혀야 한다
    failed_as_expected = False
    try:
        assert_accept_equals_delta(modified, original, removed=("존재하지 않는 글자",))
    except AssertionError:
        failed_as_expected = True
    if not failed_as_expected:
        raise AssertionError("음성 통제 실패 — 헛된 removed 주장이 통과했다")

    # 4) 구역 나누기 문단 뒤에 새 문단을 넣어도 구역이 늘지 않는다(pPr 의 sectPr 를 본뜨지 않는다)
    from docx.enum.section import WD_SECTION
    d = _base_doc(); d.add_section(WD_SECTION.NEW_PAGE); d.add_paragraph("둘째 구역.")
    n0 = len(d.sections)
    sec_p = [p for p in d.paragraphs if p._p.find(qn("w:pPr")) is not None
             and p._p.find(qn("w:pPr")).find(qn("w:sectPr")) is not None][0]
    add_tracked_paragraph(sec_p, "[2] 구역 뒤 새 문단.", author=AUTHOR)
    if len(d.sections) != n0:
        raise AssertionError("새 문단이 구역 나누기를 복사했다: %d -> %d" % (n0, len(d.sections)))

    print("tracked_edit selftest PASS (삽입·삭제·새문단 · 거절=원본 · 수락=델타 · 음성통제)")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print("tracked_edit selftest FAIL:", type(e).__name__, e)
        sys.exit(1)
