"""
patterns.py - Value and file-name patterns for your own projects.

    {n}            a unique number from the project's suffix tracker, new for every cell ({n:8} pads to 8 digits)
    {p}            the same from the project's prefix tracker ({p:8} pads to 8 digits)
    {file}         the file's number, the same everywhere in that file ({file:6} pads to 6 digits)
    {i}            the file's position in this batch: 1, 2, 3 ...
    {row}          the row (or line) number the value is written to
    {date}         today's date as dd/mm/yyyy ({date:yyyymmdd}, {date:dd-mm-yy} ... for other formats)
    {{  }}         a literal { or }

Engines carry per-file values as text with markers: OPEN + token + CLOSE, where token is
    "<k>"            legacy Netpay TxnID: the number txn_start - k
    "n<k>.<pad>"     {n}: txn_start - k, zero-padded to pad digits (0 = no padding)
    "p<k>.<pad>"     {p}: prefix_start - k
    "r<rule>_<k>.<pad>"  {n} of a rule with its own Start/End numbers: the rule's number for this
                     file + k * step (step +1 counting up, -1 counting down)
    "f<pad>"         {file}
    "i<pad>"         {i}
"""
import datetime
import re

OPEN, CLOSE = "", ""
MARK_RE = re.compile(OPEN + r"(\d+|[np]\d+\.\d+|r\d+_\d+\.\d+|f\d+|i\d+)" + CLOSE)


class Starts:
    """Where the numbers of one file begin: the suffix and prefix trackers (n, p) and, for rules
    with their own Start/End numbers, ranges = {rule: (number for this file's first cell, step)}."""
    __slots__ = ("n", "p", "ranges")

    def __init__(self, n=None, p=None, ranges=None):
        self.n, self.p, self.ranges = n, p, ranges or {}


def range_step(start, end):
    return 1 if int(end) >= int(start) else -1


def range_size(start, end):
    return abs(int(end) - int(start)) + 1
_PLACE_RE = re.compile(r"\{\{|\}\}|\{([^{}]*)\}|[{}]")
NAMES = ("n", "p", "file", "i", "row", "date")


class PatternError(Exception):
    pass


def parse(pattern):
    """[("lit", text) | ("n"|"file"|"i"|"row", pad) | ("date", format)]; raises PatternError."""
    parts, pos = [], 0
    text = str(pattern)
    for m in _PLACE_RE.finditer(text):
        if m.start() > pos:
            parts.append(("lit", text[pos:m.start()]))
        tok = m.group(0)
        if tok == "{{":
            parts.append(("lit", "{"))
        elif tok == "}}":
            parts.append(("lit", "}"))
        elif tok in ("{", "}"):
            raise PatternError(f"A single {tok} must be written as {tok}{tok} (or use a placeholder like {{n}}).")
        else:
            inner = m.group(1).strip()
            name, _, arg = inner.partition(":")
            name = name.strip().lower()
            if name not in NAMES:
                raise PatternError(f"{{{inner}}} isn't a placeholder. Use {{n}}, {{p}}, {{file}}, {{i}}, {{row}} or {{date}}.")
            if name == "date":
                fmt = arg.strip() or "dd/mm/yyyy"
                if not re.search(r"dd|mm|yy", fmt.lower()):
                    raise PatternError(f"{{date:{arg}}}: use dd, mm and yyyy (or yy), e.g. {{date:yyyymmdd}}.")
                parts.append(("date", fmt))
            else:
                pad = 0
                if arg.strip():
                    if not arg.strip().isdigit() or not 1 <= int(arg) <= 30:
                        raise PatternError(f"{{{inner}}}: the number after : is the digits to pad to (1-30).")
                    pad = int(arg)
                parts.append((name, pad))
        pos = m.end()
    if pos < len(text):
        parts.append(("lit", text[pos:]))
    return parts


def validate(pattern):
    try:
        parse(pattern)
        return None
    except PatternError as e:
        return str(e)


def uses(pattern, name):
    try:
        return any(p[0] == name for p in parse(pattern))
    except PatternError:
        return False


def n_roles(pattern):
    """(uses {n} - the suffix tracker, uses {p} - the prefix tracker)."""
    try:
        parts = parse(pattern)
    except PatternError:
        return False, False
    return any(x[0] == "n" for x in parts), any(x[0] == "p" for x in parts)


def literal(text):
    """Text that a pattern writes exactly as it is."""
    return str(text).replace("{", "{{").replace("}", "}}")


def start_at(n_start, p_start=None):
    """The per-file start handed to fill/render: an int, or (suffix start, prefix start)."""
    return n_start if p_start is None else (n_start, p_start)


def n_part(start):
    if isinstance(start, Starts):
        return start.n if start.n is not None else 0
    return start[0] if isinstance(start, tuple) else start


def format_date(fmt, day=None):
    day = day or datetime.date.today()
    out, i, low = [], 0, fmt.lower()
    while i < len(fmt):
        if low.startswith("yyyy", i):
            out.append(f"{day.year:04d}"); i += 4
        elif low.startswith("yy", i):
            out.append(f"{day.year % 100:02d}"); i += 2
        elif low.startswith("mm", i):
            out.append(f"{day.month:02d}"); i += 2
        elif low.startswith("dd", i):
            out.append(f"{day.day:02d}"); i += 2
        else:
            out.append(fmt[i]); i += 1
    return "".join(out)


def to_marked(pattern, k, row, escape=lambda s: s, kp=0, rule=None):
    """The pattern with {row} and {date} filled in and the per-file parts as markers.
    k / kp: this cell's offsets in the suffix / prefix trackers (used only if the pattern has them).
    rule: the rule's index when it has its own Start/End numbers; then {n} (and {p}) are its numbers
    and k is the cell's position among that rule's cells in the file."""
    out = []
    for kind, arg in parse(pattern):
        if rule is not None and kind in ("n", "p"):
            out.append(f"{OPEN}r{rule}_{k}.{arg}{CLOSE}")
        elif kind == "p":
            out.append(f"{OPEN}p{kp}.{arg}{CLOSE}")
        elif kind == "lit":
            out.append(escape(arg))
        elif kind == "row":
            out.append(str(row).zfill(arg))
        elif kind == "date":
            out.append(escape(format_date(arg)))
        elif kind == "n":
            out.append(f"{OPEN}n{k}.{arg}{CLOSE}")
        elif kind == "file":
            out.append(f"{OPEN}f{arg}{CLOSE}")
        else:
            out.append(f"{OPEN}i{arg}{CLOSE}")
    return "".join(out)


def fill(token, txn_start, file_no=None, index=None):
    """The text for one marker in one file."""
    if isinstance(txn_start, Starts):
        if token[0] == "r":
            head, pad = token[1:].split(".")
            rule, k = (int(x) for x in head.split("_"))
            base, step = txn_start.ranges[rule]
            return str(base + k * step).zfill(int(pad))
        n_start, p_start = txn_start.n, txn_start.p
    else:
        n_start, p_start = txn_start if isinstance(txn_start, tuple) else (txn_start, None)
    if token.isdigit():
        return str(n_start - int(token))
    kind, rest = token[0], token[1:]
    if kind in "np":
        k, pad = rest.split(".")
        base = n_start if kind == "n" else p_start
        if base is None:
            raise PatternError("This project has no prefix tracker.")
        return str(base - int(k)).zfill(int(pad))
    value = file_no if kind == "f" else index
    return str(value if value is not None else 1).zfill(int(rest))


def render(marked, txn_start, file_no=None, index=None):
    return MARK_RE.sub(lambda m: fill(m.group(1), txn_start, file_no, index), marked)


def n_offsets(marked):
    """The TxnID offsets used by a marked text (legacy and {n} markers)."""
    out = set()
    for tok in MARK_RE.findall(marked):
        if tok.isdigit():
            out.add(int(tok))
        elif tok[0] == "n":
            out.add(int(tok[1:].split(".")[0]))
    return out


def r_offsets(marked):
    """(rule, offset) pairs of the own-range numbers used by a marked text."""
    out = set()
    for tok in MARK_RE.findall(marked):
        if tok[0] == "r":
            rule, k = tok[1:].split(".")[0].split("_")
            out.add((int(rule), int(k)))
    return out


def p_offsets(marked):
    """The prefix-tracker offsets used by a marked text."""
    return {int(tok[1:].split(".")[0]) for tok in MARK_RE.findall(marked) if tok[0] == "p"}


def file_name(pattern, file_no, index):
    """A file name from a pattern ({file}, {i}, {date}; {n}, {p} and {row} aren't used in names)."""
    out = []
    for kind, arg in parse(pattern):
        if kind == "lit":
            out.append(arg)
        elif kind == "date":
            out.append(format_date(arg))
        elif kind == "file":
            out.append(str(file_no).zfill(arg))
        elif kind == "i":
            out.append(str(index).zfill(arg))
        else:
            raise PatternError(f"{{{kind}}} can't be used in a file name; use {{file}} or {{i}}.")
    return "".join(out)
