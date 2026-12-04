"""manuscript_table v2 - same module, one fix in significance_notation().

Everything is re-exported from manuscript_table unchanged; only
significance_notation() is replaced.

The fix (2026-10-19, a cohort manuscript): the 2026-08-29 version decides whether every
estimate carries the single significance level by matching ESTIMATE_RE, which
also matches reference cells such as "1.00 (ref)". A reference category never
carries a star, so in any regression table with reference rows the test failed,
the stars stayed, and the legend became "*** p<0.001." instead of "All
estimates p<0.001." - a silent change between builds of the same table
(a cohort manuscript's Table 3, two builds two months apart). v2 leaves reference cells out of the
estimate set; the null-interval guard of 2026-08-29 is unchanged.

Kept separate from manuscript_table.py on purpose (CORE §3: shared tools are
changed as _v2 and moved over only after measurement). Registration has NOT been
moved: other projects still import manuscript_table.
"""
import re

from manuscript_table import *          # noqa: F401,F403
from manuscript_table import ESTIMATE_RE

REF_RE = re.compile(r"\(\s*ref(erence)?\.?\s*\)", re.I)


def significance_notation(rows):
    """As manuscript_table.significance_notation, with reference cells
    ("1.00 (ref)") excluded from the estimates that decide stripping."""
    levels = (("*", "p<0.05"), ("**", "p<0.01"), ("***", "p<0.001"))
    text = " ".join(str(c) for r in rows for c in r)
    present = [(sym, lvl) for sym, lvl in levels
               if re.search(r"(?<!\*)" + re.escape(sym) + r"(?!\*)", text)]
    if not present:
        return rows, ""
    if len(present) > 1:
        return rows, ", ".join(sym + lvl for sym, lvl in present) + "."
    sym, lvl = present[0]
    est = [str(c).rstrip() for r in rows[1:] for c in r
           if ESTIMATE_RE.match(str(c).strip()) and not REF_RE.search(str(c))]
    if est and all(c.endswith(sym) for c in est):
        stripped = [[re.sub(r"\*+$", "", str(c).rstrip()) for c in r] for r in rows]
        return stripped, "All estimates %s." % lvl
    return rows, "%s %s." % (sym, lvl)


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8")
    hdr = ["Variable", "Crude", "Adjusted"]
    ref = ["  >=10", "1.00 (ref)", "1.00 (ref)"]
    cases = [
        ("all starred + ref rows -> strip", [hdr, ref, ["  <10", "5.04 (4.61-5.51)***", "1.40 (1.26-1.56)***"]],
         "All estimates p<0.001."),
        ("one unstarred estimate -> keep", [hdr, ref, ["  <10", "5.04 (4.61-5.51)***", "1.01 (0.61-1.67)"]],
         "*** p<0.001."),
        ("mixed levels -> list", [hdr, ["a", "1.30 (1.09-1.55)**", "1.56 (1.23-1.99)***"]],
         "**p<0.01, ***p<0.001."),
    ]
    bad = 0
    for name, rows, want in cases:
        got = significance_notation(rows)[1]
        ok = got == want
        bad += not ok
        print(("PASS" if ok else "FAIL"), name, "->", got)
    sys.exit(1 if bad else 0)
