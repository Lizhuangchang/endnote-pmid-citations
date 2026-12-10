# -*- coding: utf-8 -*-
"""Shared citation-number formatting used by all builders and add_jump_links.py.

Ordering rule (user-specified):
  - Numbers inside [] are ordered by first appearance in the document
    (ascending by the assigned number), regardless of the order typed in the
    source marker.

Two selectable DISPLAY modes (--cite-format):
  merged   (default)  adjacent numbers are merged into ONE citation group:
                        exactly 2 consecutive -> comma: 5,6
                        3+ consecutive        -> hyphen range: 5-8
                        mixed                 -> 3,5-8,12
  separate            every number keeps its OWN bracket / CITE field:
                        [29][30][31][32][33]  (never compressed)

Both modes keep byte-identical spacing between the field DisplayText and the
hyperlink runs written by add_jump_links.py (comma carries no trailing space).
"""

import re

MODE_MERGED = "merged"
MODE_SEPARATE = "separate"

MODE_ALIASES = {
    "merged": MODE_MERGED, "compact": MODE_MERGED, "grouped": MODE_MERGED,
    "compress": MODE_MERGED, "compressed": MODE_MERGED,
    "separate": MODE_SEPARATE, "plain": MODE_SEPARATE,
    "unmerged": MODE_SEPARATE, "individual": MODE_SEPARATE,
}


def normalize_mode(value):
    """Map a --cite-format value onto the canonical mode; reject unknowns."""
    key = str(value or "").strip().lower()
    if key not in MODE_ALIASES:
        raise ValueError("unknown --cite-format %r; choose from: %s"
                         % (value, ", ".join(sorted(set(MODE_ALIASES.values())))))
    return MODE_ALIASES[key]


def _runs(nums):
    """Return [(start, end), ...] of maximal consecutive runs."""
    out = []
    i = 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append((nums[i], nums[j]))
        i = j + 1
    return out


def format_numbers(nums):
    """MERGED mode body: sort by assigned number, then compress runs.

    >>> format_numbers([5, 6, 7, 8, 3])
    '3,5-8'
    >>> format_numbers([11, 12])
    '11,12'
    >>> format_numbers([1, 2, 3])
    '1-3'
    """
    nums = sorted({int(n) for n in nums})
    if not nums:
        return ""
    parts = []
    for a, b in _runs(nums):
        length = b - a + 1
        if length >= 3:
            parts.append("%d-%d" % (a, b))
        elif length == 2:
            parts.append("%d,%d" % (a, b))
        else:
            parts.append(str(a))
    return ",".join(parts)


def format_display(nums, mode=MODE_MERGED):
    """Return the complete visible citation string (with brackets).

    >>> format_display([29,30,31,32,33])
    '[29-33]'
    >>> format_display([29,30,31,32,33], 'separate')
    '[29][30][31][32][33]'
    """
    nums = sorted({int(n) for n in nums})
    if not nums:
        return ""
    if normalize_mode(mode) == MODE_SEPARATE:
        return "".join("[%d]" % n for n in nums)
    return "[%s]" % format_numbers(nums)


def extract_numbers(display):
    """Extract every number from a display such as '3,5-8,12' or '[29][30]'."""
    nums = []
    for part in re.split(r"[\[\]]", str(display)):
        for chunk in part.split(","):
            chunk = chunk.strip()
            if not chunk:
                continue
            if "-" in chunk:
                a, b = chunk.split("-", 1)
                a, b = a.strip(), b.strip()
                if a.isdigit() and b.isdigit():
                    lo, hi = int(a), int(b)
                    nums.extend(range(min(lo, hi), max(lo, hi) + 1))
            elif chunk.isdigit():
                nums.append(int(chunk))
    return nums


def tokens_from_display(display):
    """Tokenize ANY display for hyperlink construction.

    Returns [(kind, text, number), ...] where kind is 'num' or 'sep'.
    Range endpoints only receive links (matching Word/EndNote behavior).

    Handles merged ('[3,5-8,12]') and separate ('[29][30][31]') forms, so
    add_jump_links.py needs no mode flag.
    """
    s = str(display).strip()
    groups = re.findall(r"\[([^\[\]]*)\]", s)
    if not groups:
        groups = [s.strip("[] ")]
    toks = []
    for gi, inner in enumerate(groups):
        if gi:
            toks.append(("sep", "][", None))
        formatted = format_numbers(extract_numbers(inner))
        for part in formatted.split(","):
            if "-" in part:
                a, b = part.split("-", 1)
                if toks and toks[-1][0] == "num":
                    toks.append(("sep", ",", None))
                toks.append(("num", int(a), int(a)))
                toks.append(("sep", "-", None))
                toks.append(("num", int(b), int(b)))
            elif part.isdigit():
                if toks and toks[-1][0] == "num":
                    toks.append(("sep", ",", None))
                toks.append(("num", int(part), int(part)))
    return toks


if __name__ == "__main__":
    samples = ([5, 6, 7, 8, 3], [11, 12], [1, 2, 3], [29, 30, 31, 32, 33],
               [3, 5, 6, 7, 8, 12], [1, 2])
    for s in samples:
        for mode in (MODE_MERGED, MODE_SEPARATE):
            d = format_display(s, mode)
            toks = tokens_from_display(d)
            shown = "".join(x[1] if isinstance(x[1], str) else str(x[1]) for x in toks)
            print("%-24s %-9s -> %-28s tokens:%-28s links:%s"
                  % (str(s), mode, d, shown,
                     [x[2] for x in toks if x[0] == "num"]))
