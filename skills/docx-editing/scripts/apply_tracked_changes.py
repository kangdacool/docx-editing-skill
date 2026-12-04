#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""apply_tracked_changes — 사람이 변경추적으로 고친 docx 를 «원고 소스(.md, {{키}} 자리표시자)»에 되옮긴다.

    python apply_tracked_changes.py REVIEWED.docx SECTIONS_DIR --values VALUES.json [--dry]
    python apply_tracked_changes.py REVIEWED.docx SECTIONS_DIR --values-py "core.t4_values:V_lang" --values-arg ko [--dry]

왜 있나. 공저자는 «빌드된 docx»를 고쳐 보내고, 정본은 «sections/*.md + 수치 사전»이다. 손으로 옮기면 빠지고
(2026-10-14: 67문단), 확정문을 그대로 붙이면 {{키}}가 사라져 다음 재분석에서 숫자가 안 따라온다. 이 도구는:
  1. 변경추적 문단마다 원문(삭제 적용 전)과 확정문(삽입 적용)을 만든다. 메모 표시는 뺀다.
  2. .md 블록(빈 줄 구분)을 수치 사전으로 렌더해 «원문»과 같은 블록을 찾는다(제목 `##`·굵게 `**`·줄바꿈은 무시).
  3. 그 블록을 확정문으로 바꾸되, 렌더값을 원래 {{키}}로 되돌린다(긴 값부터, 값마다 한 번).
  4. 새 블록을 다시 렌더해 확정문과 «글자 단위로 같은지» 확인한다 — 다르면 적용하지 않고 [실패]로 보고한다.
«대응 없음»은 소스에 없는 문단(표 캡션·주석·라벨·제목)이다 — 그것은 빌더(캡션 사전)에서 손으로 고친다.

값 사전: --values JSON(키→문자열) 또는 --values-py "모듈:이름"(dict 이거나, --values-arg 를 받아 dict 를 돌려주는 함수).
--values-py 의 모듈은 --sys-path (기본: SECTIONS_DIR 의 상위 두 단계까지) 에서 찾는다.
메모(comments)는 옮기지 않는다 — korean-prose/scripts/review_pairs.py 가 comments.tsv 로 뽑아 주고, 판단은 사람이 한다.

첫 적용: KHP rd_age65 2026-10-14(51/51 적용, 왕복 불일치 0). 그 프로젝트 사본 = rd_age65/tools/apply_review_261014.py.
"""
import argparse
import importlib
import json
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


# ───────────────────────────── 1. docx 변경추적 → (원문, 확정문)
def _norm(s):
    return re.sub(r"\s+", " ", s).strip()


def _text(p, mode):
    out = []
    for el in p.iter():
        if el.tag == W + "t":
            anc = {a.tag for a in el.iterancestors()}
            if W + "del" in anc or (W + "ins" in anc and mode == "orig"):
                continue
            out.append(el.text or "")
        elif el.tag == W + "delText" and mode == "orig":
            out.append(el.text or "")
    return _norm("".join(out))


def docx_pairs(docx):
    doc = etree.fromstring(zipfile.ZipFile(docx).read("word/document.xml"))
    pairs = []
    for p in doc.iter(W + "p"):
        if p.find(f".//{W}ins") is None and p.find(f".//{W}del") is None:
            continue
        o, a = _text(p, "orig"), _text(p, "acc")
        if o != a:
            pairs.append((o, a))
    return pairs


# ───────────────────────────── 2. md 블록 ↔ 렌더
def make_renderer(values):
    def fill(s):
        return re.sub(r"\{\{(\w+)\}\}", lambda m: str(values[m.group(1)]), s)

    def render_block(b):
        s = _norm(b.replace("\n", " "))
        s = re.sub(r"^#+\s*", "", s).replace("**", "")
        return _norm(fill(s))

    def re_placeholder(acc, block):
        keys = re.findall(r"\{\{(\w+)\}\}", block)
        vals = sorted({k: str(values[k]) for k in keys}.items(), key=lambda kv: -len(kv[1]))
        out = acc
        for k, v in vals:
            if v in out:
                out = out.replace(v, "{{" + k + "}}", 1)
            else:
                return None, k
        return out, None

    return render_block, re_placeholder


def load_values(a, sections_dir):
    if a.values:
        return json.loads(Path(a.values).read_text(encoding="utf-8"))
    if a.values_py:
        mod, _, name = a.values_py.partition(":")
        roots = a.sys_path or [str(sections_dir), str(sections_dir.parent), str(sections_dir.parents[1]),
                               str(sections_dir.parents[2]) if len(sections_dir.parents) > 2 else str(sections_dir)]
        for r in roots:
            if r not in sys.path:
                sys.path.insert(0, r)
        obj = getattr(importlib.import_module(mod), name)
        return obj(a.values_arg) if callable(obj) else obj
    return {}


# ───────────────────────────── 3. 적용
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx"); ap.add_argument("sections_dir")
    ap.add_argument("--values", help="키→값 JSON")
    ap.add_argument("--values-py", help="모듈:이름 (dict 또는 함수)")
    ap.add_argument("--values-arg", help="--values-py 가 함수일 때 넘길 인자(예: ko)")
    ap.add_argument("--sys-path", nargs="*")
    ap.add_argument("--glob", default="*.md")
    ap.add_argument("--dry", action="store_true")
    a = ap.parse_args()
    sections_dir = Path(a.sections_dir).resolve()
    values = load_values(a, sections_dir)
    render_block, re_placeholder = make_renderer(values)

    pairs = docx_pairs(a.docx)
    files = {f: f.read_text(encoding="utf-8") for f in sorted(sections_dir.glob(a.glob))}
    split, index = {}, {}
    for f, t in files.items():
        bl = re.split(r"\n[ \t]*\n", t)
        split[f] = bl
        for i, b in enumerate(bl):
            r = render_block(b)
            if r:
                index.setdefault(r, (f, i))
    applied, missing, failed = [], [], []
    for o, acc in pairs:
        hit = index.get(o)
        if hit is None:
            missing.append(o[:70]); continue
        f, i = hit
        block = split[f][i]
        m = re.match(r"^(#+\s*)", block)
        prefix = m.group(1) if m else ""
        bold = block.lstrip("# ").startswith("**")
        new, bad = re_placeholder(acc, block)
        if new is None:
            failed.append((f.name, i, f"값 {bad} 을 확정문에서 못 찾음 (공저자가 숫자를 고쳤는가?)")); continue
        if bold:
            new = re.sub(r"^(\S+?\.)\s", r"**\1** ", new, count=1)
        new_block = prefix + new
        if render_block(new_block) != acc:
            failed.append((f.name, i, "왕복 불일치")); continue
        split[f][i] = new_block
        applied.append((f.name, i))
    print(f"변경추적 문단 {len(pairs)} · 적용 {len(applied)} · 대응 없음 {len(missing)} · 실패 {len(failed)}")
    for x in missing:
        print("  [대응 없음]", x)
    for x in failed:
        print("  [실패]", x)
    if a.dry:
        return 1 if failed else 0
    for f, bl in split.items():
        new = "\n\n".join(bl)
        if not new.endswith("\n"):
            new += "\n"
        if new != files[f]:
            f.write_text(new, encoding="utf-8")
            print("  썼음:", f.name)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
