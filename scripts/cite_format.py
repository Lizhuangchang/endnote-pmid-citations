# -*- coding: utf-8 -*-
"""Shared citation-number formatting used by build_endnote_docx.py and
add_jump_links.py.

Rule (user-specified):
  - Numbers inside [] are ordered by first appearance in the document
    (ascending by the assigned number).
  - A run of exactly 2 consecutive numbers is written with a comma: 5,6
  - A run of 3 or more consecutive numbers uses a hyphen between endpoints: 5-8
  - Non-consecutive numbers are always comma-separated: 3,5-8,12
"""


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
    """Format a list of citation numbers into the [] display string.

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


def extract_numbers(display):
    """Extract all numbers from a display string such as '3,5-8,12'."""
    nums = []
    for part in str(display).strip("[] ").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            a, b = a.strip(), b.strip()
            if a.isdigit() and b.isdigit():
                lo, hi = int(a), int(b)
                nums.extend(range(min(lo, hi), max(lo, hi) + 1))
        elif part.isdigit():
            nums.append(int(part))
    return nums


def tokens_from_display(display):
    """Tokenize a display string for hyperlink construction.

    Returns [(kind, text, number), ...] where kind is 'num' or 'sep'.
    Range endpoints only receive links (matching Word/EndNote behavior).
    """
    formatted = format_numbers(extract_numbers(display))
    toks = []
    for part in formatted.split(","):
        if "-" in part:
            a, b = part.split("-", 1)
            if toks:
                toks.append(("sep", ", ", None))
            toks.append(("num", int(a), int(a)))
            toks.append(("sep", "-", None))
            toks.append(("num", int(b), int(b)))
        elif part.isdigit():
            if toks and toks[-1][0] == "num":
                toks.append(("sep", ", ", None))
            toks.append(("num", int(part), int(part)))
    return toks


if __name__ == "__main__":
    for sample in ([5, 6, 7, 8, 3], [11, 12], [1, 2, 3], [3, 5, 6, 7, 9, 10], [1, 2]):
        print(sample, "->", format_numbers(sample))
