# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""DMS <-> DD conversion engine. Exact decimal arithmetic (int), no floating point in results."""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
import json
import math
import re
from typing import Any, Callable, Optional


def _js_round(x: float) -> int:
    """JavaScript Math.round(x) for finite numbers: half toward +infinity."""
    return math.floor(x + 0.5)


@dataclass
class ExactValue:
    neg: bool
    num: int
    den: int


@dataclass
class DecParts:
    m: int
    s: int


@dataclass
class DmsParts:
    neg: bool
    d: str
    m: str
    s: str


@dataclass
class DdmParts:
    neg: bool
    d: str
    m: str


@dataclass
class Token:
    t: str
    start: int
    end: int
    h: str = ""
    u: str = ""
    neg: bool = False
    str: str = ""
    int: bool = False
    int_digits: int = 0
    unit: Optional[str] = None
    colon: bool = False
    run: int = 0


@dataclass
class Segment:
    nums: list[Token] = field(default_factory=list)
    hemi: Optional[Token] = None


@dataclass
class RawCoord:
    nums: list[Token]
    units: list[Optional[str]]
    hemi: Optional[Token]
    marker: bool = False
    bad: str = ""
    note: str = ""
    seg: Optional[Segment] = None


@dataclass
class RowGroup:
    mode: str
    coords: Optional[list[RawCoord]] = None
    nums: list[Token] = field(default_factory=list)


@dataclass
class Coord:
    v: ExactValue
    kind: str
    dec: int
    parts: list[str]
    packed: bool
    colon: bool
    marker: bool
    hemi: Optional[str]
    signed: bool
    axis: Optional[str]
    axis_final: Optional[str]
    errs: list[str]
    notes: list[str]
    src: str
    start: int
    end: int


@dataclass
class ExtraVal:
    idx: int
    text: str


@dataclass
class ExtraCol:
    idx: int
    name: str


@dataclass
class Row:
    line: int
    raw: str
    fields: list[str]
    status: str = "blank"
    id: str = ""
    extras: list[ExtraVal] = field(default_factory=list)
    errs: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    lat: Optional[Coord] = None
    lon: Optional[Coord] = None
    single: Optional[Coord] = None
    lon_first: bool = False
    far: bool = False
    coords: Optional[list[Coord]] = None
    id_idx: Optional[int] = None
    J: str = ""
    spans: list[tuple[int, int]] = field(default_factory=list)
    from_idx: int = 0
    forced_id: Optional[str] = None
    toks: list[Token] = field(default_factory=list)
    g: Optional[RowGroup] = None
    has_data: bool = False


@dataclass
class AutoPrecision:
    dd: int
    sec: int
    min: int


@dataclass
class Counts:
    ok: int
    warn: int
    err: int
    skip: int
    header: int
    data: int


@dataclass
class ConvertInfo:
    delim: Optional[str]
    dec_comma: bool
    has_header: bool
    header: Optional[list[str]]
    column_mode: bool
    layout: Optional[str]
    shape: str
    order: str
    order_note: str
    header_order: Optional[str]
    header_lat: str
    header_lon: str
    suggest: str
    kinds: dict[str, int]
    single_name: str
    id_name: str
    extra_cols: list[ExtraCol]
    has_id: bool
    auto: AutoPrecision
    counts: Counts
    symbols: int
    colon: int
    packed: int
    plain: int
    letters: int
    signs: int
    lon_first: int


@dataclass
class ConvertResult:
    rows: list[Row]
    info: ConvertInfo


@dataclass
class TableCol:
    h: str
    f: Callable[[Row], Any]


@dataclass
class TableLine:
    kind: str
    r: Optional[Row] = None


@dataclass
class TableResult:
    cols: list[TableCol]
    lines: list[TableLine]
    fmts: list[str]
    dp: dict[str, int]


# ---------- exact decimal arithmetic ----------
def pow10(n: int) -> int:
    return 10 ** int(n)


def round_div(a: int, b: int) -> int:
    """Exact integer rounding for a, b >= 0, half away from zero."""
    return (2 * a + b) // (2 * b)


def dec_parts(s: str) -> DecParts:
    k = s.find(".")
    if k < 0:
        return DecParts(m=int(s or "0"), s=0)
    f = s[k + 1:]
    return DecParts(m=int((s[:k] + f) or "0"), s=len(f))


def geq(s: str, n: int) -> bool:
    p = dec_parts(s)
    return p.m >= int(n) * pow10(p.s)


def make_value(parts: list[str], neg: bool) -> ExactValue:
    w = (3600, 60, 1)
    ps = [dec_parts(p) for p in parts]
    max_scale = max(p.s for p in ps)
    num = 0
    for i, p in enumerate(ps):
        num += p.m * w[i] * pow10(max_scale - p.s)
    return ExactValue(neg=bool(neg) and num != 0, num=num, den=3600 * pow10(max_scale))


def cmp_deg(v: ExactValue, deg: int) -> int:
    t = int(deg) * v.den
    if v.num > t:
        return 1
    if v.num < t:
        return -1
    return 0


def to_float(v: ExactValue) -> float:
    x = v.num / v.den
    return -x if v.neg else x


def fmt_fixed(q: int, dp: int) -> str:
    s = str(q)
    if not dp:
        return s
    s = s.rjust(dp + 1, "0")
    return s[:-dp] + "." + s[-dp:]


def pad2(s: str) -> str:
    k = s.find(".")
    ip = len(s) if k < 0 else k
    return ("0" * (2 - ip) + s) if ip < 2 else s


def dd_str(v: ExactValue, dp: int) -> str:
    q = round_div(v.num * pow10(dp), v.den)
    sign = "-" if (v.neg and q != 0) else ""
    return sign + fmt_fixed(q, dp)


def dms_parts(v: ExactValue, dp: int) -> DmsParts:
    u = pow10(dp)
    total = round_div(v.num * 3600 * u, v.den)
    d = total // (3600 * u)
    r = total % (3600 * u)
    return DmsParts(
        neg=v.neg and total != 0,
        d=str(d),
        m=pad2(str(r // (60 * u))),
        s=pad2(fmt_fixed(r % (60 * u), dp)),
    )


def ddm_parts(v: ExactValue, dp: int) -> DdmParts:
    u = pow10(dp)
    total = round_div(v.num * 60 * u, v.den)
    return DdmParts(
        neg=v.neg and total != 0,
        d=str(total // (60 * u)),
        m=pad2(fmt_fixed(total % (60 * u), dp)),
    )


STYLES: dict[str, dict[str, str]] = {
    "sym": {"d": "\xb0 ", "m": "' ", "s": '"', "hemi": "suffix", "hs": " "},
    "unicode": {"d": "\xb0 ", "m": "\u2032 ", "s": "\u2033", "hemi": "suffix", "hs": " "},
    "compact": {"d": "\xb0", "m": "'", "s": '"', "hemi": "suffix", "hs": ""},
    "space": {"d": " ", "m": " ", "s": "", "hemi": "suffix", "hs": " "},
    "colon": {"d": ":", "m": ":", "s": "", "hemi": "suffix", "hs": " "},
    "prefix": {"d": "\xb0 ", "m": "' ", "s": '"', "hemi": "prefix", "hs": " "},
    "signed": {"d": "\xb0 ", "m": "' ", "s": '"', "hemi": "sign", "hs": ""},
}


def hemi_of(neg: bool, axis: Optional[str]) -> str:
    if axis == "lat":
        return "S" if neg else "N"
    if axis == "lon":
        return "W" if neg else "E"
    return ""


def wrap_hemi(body: str, neg: bool, axis: Optional[str], st: dict[str, str]) -> str:
    h = hemi_of(neg, axis)
    if not h or st["hemi"] == "sign":
        return ("-" if neg else "") + body
    if st["hemi"] == "prefix":
        return h + " " + body
    return body + st["hs"] + h


def fmt_dms(v: ExactValue, axis: Optional[str], dp: int, style: str) -> str:
    st = STYLES.get(style, STYLES["sym"])
    p = dms_parts(v, dp)
    return wrap_hemi(p.d + st["d"] + p.m + st["m"] + p.s + st["s"], p.neg, axis, st)


def fmt_ddm(v: ExactValue, axis: Optional[str], dp: int, style: str) -> str:
    st = STYLES.get(style, STYLES["sym"])
    p = ddm_parts(v, dp)
    if style in ("space", "colon"):
        m_sym = ""
    elif style == "unicode":
        m_sym = "\u2032"
    else:
        m_sym = "'"
    return wrap_hemi(p.d + st["d"] + p.m + m_sym, p.neg, axis, st)


def fmt_value(c: Coord, fmt: str, dp: int, style: str) -> str:
    if fmt == "DD":
        return dd_str(c.v, dp)
    if fmt == "DMS":
        return fmt_dms(c.v, c.axis_final, dp, style)
    return fmt_ddm(c.v, c.axis_final, dp, style)


# ---------- text normalisation (length-preserving) ----------
CMAP: dict[str, str] = {}
for _ch in "\u2032\u2019\u2018\xb4`\u02b9\u02bc":
    CMAP[_ch] = "'"
for _ch in "\u2033\u201d\u201c\u02ba":
    CMAP[_ch] = '"'
for _ch in "\xba\u02da\u1d52":
    CMAP[_ch] = "\xb0"
for _ch in "\u2212\u2013\u2014\u2010\u2011":
    CMAP[_ch] = "-"
for _ch in "\xa0\u2007\u202f\u2009\u3000\t":
    CMAP[_ch] = " "


def normalize(s: str) -> str:
    return "".join(CMAP.get(c, c) for c in s).replace("''", '" ')


# ---------- tokenizer ----------
SEP = {" ", ";", "|", "(", ")", "[", "]", "{", "}"}


def _is_ascii_digit(ch: str) -> bool:
    return "0" <= ch <= "9"


def chunks(s: str, from_idx: int, dec_comma: bool) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    n = len(s)

    def is_sep(k: int) -> bool:
        c = s[k]
        if c in SEP:
            return True
        if c == ",":
            prev_dig = k > 0 and _is_ascii_digit(s[k - 1])
            next_dig = k + 1 < n and _is_ascii_digit(s[k + 1])
            return not (dec_comma and prev_dig and next_dig)
        return False

    i = from_idx
    while i < n:
        while i < n and is_sep(i):
            i += 1
        if i >= n:
            break
        j = i
        while j < n and not is_sep(j):
            j += 1
        out.append({"s": s[i:j], "start": i, "end": j})
        i = j
    return out


UNITRE = re.compile(
    r"(\xb0|[Dd]egrees|[Dd]egree|[Dd]eg|d(?![A-Za-z])|'|\"|minutes|minute|mins|min|m(?![A-Za-z])|seconds|second|secs|sec|s(?![A-Za-z])|:)"
)
_NUMRE_COMMA = re.compile(r"[+-]?[0-9]+(?:[.,][0-9]+)?")
_NUMRE_DOT = re.compile(r"[+-]?[0-9]+(?:\.[0-9]+)?")
_HEMI_WORD_RE = re.compile(r"(?:north|south|east|west)", re.IGNORECASE)
_HEMI_CH_RE = re.compile(r"[NSEWnsew]")


def unit_of(u: str) -> str:
    if u == ":":
        return ":"
    if u == "\xb0" or u[0] in ("D", "d"):
        return "d"
    if u == "'" or u[0] == "m":
        return "m"
    return "s"


LABEL = re.compile(r"^(latitude|lat|longitude|long|lng|lon)\s*([:=])?", re.IGNORECASE)


def tok_chunk(s: str, off: int, dec_comma: bool) -> Optional[list[Token]]:
    if _HEMI_WORD_RE.fullmatch(s):
        return [Token(t="hemi", h=s[0].upper(), start=off, end=off + len(s))]
    numre = _NUMRE_COMMA if dec_comma else _NUMRE_DOT
    toks: list[Token] = []
    i = 0
    lab = LABEL.match(s)
    if lab and (len(lab.group(0)) == len(s) or lab.group(2)):
        toks.append(Token(t="label", start=off, end=off + len(lab.group(0))))
        i = len(lab.group(0))
    while i < len(s):
        ch = s[i]
        if _HEMI_CH_RE.fullmatch(ch):
            nx = s[i + 1] if i + 1 < len(s) else None
            if nx is None or _is_ascii_digit(nx):
                toks.append(Token(t="hemi", h=ch.upper(), start=off + i, end=off + i + 1))
                i += 1
                continue
            return None
        if ch in ("\xb0", "'", '"'):
            u_code = "d" if ch == "\xb0" else ("m" if ch == "'" else "s")
            toks.append(Token(t="unit", u=u_code, start=off + i, end=off + i + 1))
            i += 1
            continue
        m = numre.match(s, i)
        if m:
            raw = m.group(0)
            if raw[0] in ("+", "-") and i != 0:
                return None
            body = (raw[1:] if raw[0] in ("+", "-") else raw).replace(",", ".")
            tok = Token(
                t="num",
                neg=raw[0] == "-",
                str=body,
                int="." not in body,
                int_digits=len(body.split(".", 1)[0]),
                start=off + i,
                end=off + i + len(raw),
                unit=None,
            )
            i += len(raw)
            u = UNITRE.match(s, i)
            if u:
                tok.unit = unit_of(u.group(0))
                i += len(u.group(0))
                tok.end = off + i
            toks.append(tok)
            continue
        return None
    return toks


def tokenize(jn: str, from_idx: int, dec_comma: bool) -> list[Token]:
    raw: list[Token] = []
    for c in chunks(jn, from_idx, dec_comma):
        s = c["s"]
        off = c["start"]
        if len(s) > 2 and s[0] in ('"', "'") and s[-1] == s[0] and not any(ch in s[1:-1] for ch in "\xb0'\""):
            s = s[1:-1]
            off += 1
        t = tok_chunk(s, off, dec_comma)
        if t is not None:
            raw.extend(t)
        else:
            raw.append(Token(t="brk", start=c["start"], end=c["end"]))
    toks: list[Token] = []
    for t in raw:
        if t.t == "unit":
            if toks and toks[-1].t == "num" and not toks[-1].unit:
                toks[-1].unit = t.u
                toks[-1].end = t.end
            continue
        toks.append(t)
    i = 0
    while i < len(toks):
        t = toks[i]
        if t.t != "num" or t.unit != ":":
            i += 1
            continue
        a = toks[i + 1] if i + 1 < len(toks) else None
        b = toks[i + 2] if i + 2 < len(toks) else None
        if a and a.t == "num" and (a.unit is None or a.unit == ":"):
            t.unit = "d"
            t.colon = True
            if a.unit == ":" and b and b.t == "num" and b.unit is None:
                a.unit = "m"
                b.unit = "s"
                a.colon = True
                b.colon = True
                i += 2
            else:
                a.unit = "m"
                a.colon = True
                i += 1
        else:
            t.unit = None
        i += 1
    # N/S/E/W (or North...) with no number beside it is ordinary text, e.g. "Well, north side"
    for idx, t in enumerate(toks):
        if t.t != "hemi":
            continue
        p = toks[idx - 1] if idx > 0 else None
        n = toks[idx + 1] if idx + 1 < len(toks) else None
        if not (p and p.t == "num") and not (n and n.t == "num"):
            t.t = "brk"
    return toks


# ---------- grouping numbers into coordinates ----------
def fl(t: Token) -> float:
    return float(t.str)


def struct_ok(w: list[Token]) -> bool:
    """Shape only: whole numbers everywhere but the last part, a sign only on the first."""
    return 0 < len(w) <= 3 and all(
        (i == len(w) - 1 or t.int) and (i == 0 or not t.neg)
        for i, t in enumerate(w)
    )


def valid_window(w: list[Token], h: Optional[str], allow_packed: bool = True, range_check: bool = True) -> bool:
    if not w or len(w) > 3:
        return False
    for i, tok in enumerate(w):
        if i < len(w) - 1 and not tok.int:
            return False
        if i > 0 and tok.neg:
            return False
    max_deg = (90 if h in ("N", "S") else 180) if h else 180
    if len(w) == 1:
        t = w[0]
        if h and allow_packed and not t.unit and (t.int_digits >= 4 or fl(t) > 180):
            return valid_packed(t, max_deg if range_check else 999)
        return (not range_check) or fl(t) <= max_deg
    if range_check and fl(w[0]) > max_deg:
        return False
    if fl(w[1]) >= 60:
        return False
    if len(w) > 2 and fl(w[2]) >= 60:
        return False
    return True


def packed_parts(s: str) -> list[str]:
    if "." in s:
        ip, fp = s.split(".", 1)
    else:
        ip, fp = s, ""
    frac = ("." + fp) if fp else ""
    if len(ip) >= 6:
        return [ip[:-4], ip[-4:-2], ip[-2:] + frac]
    return [ip[:-2] or "0", ip[-2:] + frac]


def valid_packed(t: Token, max_deg: int) -> bool:
    p = packed_parts(t.str)
    if float(p[0]) > max_deg or float(p[1]) >= 60:
        return False
    if len(p) > 2 and float(p[2]) >= 60:
        return False
    return True


def group_marker(toks: list[Token]) -> list[RawCoord]:
    sig = [t for t in toks if t.t in ("num", "hemi")]
    prefix = False
    hs = [k for k, t in enumerate(sig) if t.t == "hemi"]
    if hs and sig[-1].t == "num":
        prefix = all(
            k + 1 < len(sig) and sig[k + 1].t == "num" and sig[k + 1].unit == "d"
            for k in hs
        )
    coords: list[RawCoord] = []
    cur: Optional[RawCoord] = None
    pend: Optional[Token] = None

    def close() -> None:
        nonlocal cur
        if cur is not None:
            coords.append(cur)
        cur = None

    def open_coord(tk: Token, unit: Optional[str]) -> None:
        nonlocal cur, pend
        close()
        cur = RawCoord(nums=[tk], units=[unit], hemi=pend, marker=bool(unit))
        pend = None

    for tk in toks:
        if tk.t == "label":
            continue
        if tk.t == "brk":
            close()
            continue
        if tk.t == "hemi":
            if not prefix and cur is not None and not cur.hemi:
                cur.hemi = tk
                close()
            else:
                close()
                pend = tk
            continue
        u = tk.unit
        n = len(cur.nums) if cur is not None else 0
        last_u = cur.units[n - 1] if (cur is not None and n) else None
        last = cur.nums[n - 1] if (cur is not None and n) else None
        if u == "d":
            open_coord(tk, "d")
            continue
        if u == "m":
            if cur is not None and n == 1 and (last_u == "d" or last_u is None) and last is not None and last.int:
                cur.nums.append(tk)
                cur.units.append("m")
                cur.marker = True
            else:
                open_coord(tk, "m")
                if cur is not None:
                    cur.bad = "Minutes value has no degrees in front of it"
            continue
        if u == "s":
            if cur is not None and n == 2 and last_u == "m" and last is not None and last.int:
                cur.nums.append(tk)
                cur.units.append("s")
            else:
                open_coord(tk, "s")
                if cur is not None:
                    cur.bad = "Seconds value has no degrees and minutes in front of it"
            continue
        if cur is not None and n < 3 and last is not None and last.int and ((last_u in ("d", "m")) if cur.marker else True):
            cur.nums.append(tk)
            cur.units.append(("m" if last_u == "d" else "s") if cur.marker else None)
            continue
        open_coord(tk, None)
    close()
    # a lone unmarked integer next to marked coordinates is an ID, not a coordinate
    if any(c.marker for c in coords):
        return [c for c in coords if c.marker or c.hemi or len(c.nums) > 1 or not c.nums[0].int]
    return coords


def segment(toks: list[Token], style: str) -> list[Segment]:
    segs: list[Segment] = []
    cur = Segment()

    def push() -> None:
        nonlocal cur
        if cur.nums or cur.hemi is not None:
            segs.append(cur)
        cur = Segment()

    for t in toks:
        if t.t == "label":
            continue
        if t.t == "brk":
            push()
            continue
        if t.t == "hemi":
            if style == "suffix":
                cur.hemi = t
                push()
            else:
                push()
                cur.hemi = t
            continue
        cur.nums.append(t)
    push()
    return segs


def group_hemi(toks: list[Token]) -> list[RawCoord]:
    best: Optional[list[RawCoord]] = None
    best_score = -1e9
    for style in ("suffix", "prefix"):
        segs = segment(toks, style)
        hsegs = [s for s in segs if s.hemi is not None and s.nums]
        empty = sum(1 for s in segs if s.hemi is not None and not s.nums)
        if not hsegs:
            continue
        win = (lambda nums, k: nums[-k:]) if style == "suffix" else (lambda nums, k: nums[:k])
        ksets = [
            [k for k in (3, 2, 1) if k <= len(s.nums) and valid_window(win(s.nums, k), s.hemi.h if s.hemi else None, True, False)]
            for s in hsegs
        ]
        common = [k for k in (3, 2, 1) if all(k in ks for ks in ksets)]
        # Minutes or seconds of 60+ make the full reading invalid. Shrinking the window would then turn the degrees into an
        # "ID" and convert the rest without a word. If that leaves numbers stranded between the two values it is a typo:
        # keep the full reading so the line is reported. Otherwise convert, but flag the line.
        k_s = next((k for k in (3, 2, 1) if all(len(s.nums) >= k and struct_ok(win(s.nums, k)) for s in hsegs)), 0)
        between = (lambda i: i > 0) if style == "suffix" else (lambda i: i < len(hsegs) - 1)
        k_all = common[0] if common else 0
        shrunk = False
        if k_all and k_s > k_all:
            if any(between(i) and len(s.nums) > k_all for i, s in enumerate(hsegs)):
                k_all = k_s
            else:
                shrunk = True
        coords: list[RawCoord] = []
        bad = 0
        for i, s in enumerate(hsegs):
            ks = ksets[i]
            k = k_all or (ks[0] if ks else min(3, len(s.nums)))
            if not ks:
                bad += 1
            w = win(s.nums, k)
            c = RawCoord(nums=w, units=[None] * len(w), hemi=s.hemi, marker=False, seg=s)
            if shrunk and len(s.nums) > k:
                c.note = "A number beside this value was left out because the minutes or seconds would be 60 or more; check this line"
            coords.append(c)
        if len(coords) == 1:
            c = coords[0]
            k = len(c.nums)
            s = c.seg
            partner = None
            if s is not None:
                if style == "suffix":
                    s_idx = segs.index(s)
                    nx = segs[s_idx + 1] if s_idx + 1 < len(segs) else None
                    if nx is not None and nx.hemi is None and len(nx.nums) >= k:
                        partner = nx.nums[:k]
                elif len(s.nums) >= 2 * k:
                    partner = s.nums[k:2 * k]
            if partner is not None and valid_window(partner, None, False):
                coords.append(RawCoord(nums=partner, units=[None] * len(partner), hemi=None, marker=False))
        axes = [("lat" if c.hemi.h in ("N", "S") else "lon") for c in coords if c.hemi is not None]
        score = len(coords) * 10 - bad * 20 - empty * 5
        if len(axes) == 2 and axes[0] != axes[1]:
            score += 10
        if score > best_score:
            best_score = score
            best = coords
    return best or []


def group_row(toks: list[Token]) -> RowGroup:
    nums = [t for t in toks if t.t == "num"]
    if not nums:
        return RowGroup(mode="none", coords=[])
    if any(t.unit for t in nums):
        return RowGroup(mode="marker", coords=group_marker(toks))
    if any(t.t == "hemi" for t in toks):
        hc = group_hemi(toks)
        if hc:
            return RowGroup(mode="hemi", coords=hc)
    run = 0
    pn: list[Token] = []
    for t in toks:
        if t.t == "brk":
            run += 1
        elif t.t == "num":
            t.run = run
            pn.append(t)
    return RowGroup(mode="plain", nums=pn, coords=None)


# plain numbers (no symbols, no N/S/E/W): one layout is chosen for the whole dataset
LAYOUTS: list[dict[str, Any]] = [
    {"lead": 0, "k": 3, "c": 2, "name": "DMS pair"},
    {"lead": 1, "k": 3, "c": 2, "name": "ID + DMS pair"},
    {"lead": 0, "k": 1, "c": 2, "name": "DD pair"},
    {"lead": 1, "k": 1, "c": 2, "name": "ID + DD pair"},
    {"lead": 0, "k": 2, "c": 2, "name": "DDM pair"},
    {"lead": 1, "k": 2, "c": 2, "name": "ID + DDM pair"},
    {"lead": 0, "k": 3, "c": 1, "name": "DMS"},
    {"lead": 1, "k": 3, "c": 1, "name": "ID + DMS"},
    {"lead": 0, "k": 2, "c": 1, "name": "DDM"},
    {"lead": 1, "k": 2, "c": 1, "name": "ID + DDM"},
    {"lead": 0, "k": 1, "c": 1, "name": "DD"},
    {"lead": 1, "k": 1, "c": 1, "name": "ID + DD"},
]


def fit_layout(
    nums: list[Token],
    layout: dict[str, Any],
    allow_trail: bool,
    strict: bool,
    force: bool = False,
) -> Optional[list[list[Token]]]:
    """force: accept layout on shape alone so out-of-range parts are reported as errors."""
    need = layout["lead"] + layout["k"] * layout["c"]
    if len(nums) < need or (not allow_trail and len(nums) != need):
        return None
    if layout["lead"] and not nums[0].int:
        return None
    out: list[list[Token]] = []
    for c in range(layout["c"]):
        w = nums[layout["lead"] + c * layout["k"]:layout["lead"] + (c + 1) * layout["k"]]
        if any(t.run != w[0].run for t in w):
            return None
        if (not struct_ok(w)) if force else (not valid_window(w, None, False)):
            return None
        out.append(w)
    if layout["c"] == 2 and not force:
        a = out[0][-1]
        b = out[1][-1]
        if abs(fl(out[0][0])) > 90 and abs(fl(out[1][0])) > 90:
            return None
        if strict and layout["k"] < 3 and a.int != b.int:
            return None
        if strict and layout["k"] == 1 and a.int and b.int:
            return None
    return out


# ---------- coordinate construction ----------
def build_coord(c: RawCoord, j_line: str) -> Coord:
    n = c.nums
    errs: list[str] = []
    notes: list[str] = []
    packed = False
    if len(n) == 1 and not n[0].unit and c.hemi is not None and (n[0].int_digits >= 4 or fl(n[0]) > 180):
        parts = packed_parts(n[0].str)
        packed = True
    else:
        parts = [t.str for t in n]
    if c.bad:
        errs.append(c.bad)
    if c.note:
        notes.append(c.note)
    if any("." in p for p in parts[:-1]):
        errs.append("Only the last part (degrees, minutes or seconds) may have decimals")
    if any(t.neg for t in n[1:]):
        errs.append("Minus sign in the middle of the value")
    if len(parts) > 1 and geq(parts[1], 60):
        errs.append(f"Minutes must be below 60 (found {parts[1]})")
    if len(parts) > 2 and geq(parts[2], 60):
        errs.append(f"Seconds must be below 60 (found {parts[2]})")
    neg = n[0].neg
    h = c.hemi.h if c.hemi is not None else None
    h_neg = h in ("S", "W")
    if neg and h and not h_neg:
        errs.append(f"Minus sign conflicts with {h}")
    if neg and h_neg:
        notes.append(f"Both a minus sign and {h} given; read as {h}")
    kind = "DMS" if len(parts) == 3 else ("DDM" if len(parts) == 2 else "DD")
    v = make_value(parts, neg or h_neg)
    last_part = parts[-1]
    dec = len(last_part.split(".", 1)[1]) if "." in last_part else 0
    start = n[0].start
    end = n[-1].end
    if c.hemi is not None:
        start = min(start, c.hemi.start)
        end = max(end, c.hemi.end)
    return Coord(
        v=v,
        kind=kind,
        dec=dec,
        parts=parts,
        packed=packed,
        colon=any(t.colon for t in n),
        marker=bool(c.marker) or any(bool(t.unit) for t in n),
        hemi=h,
        signed=neg,
        axis=("lat" if h in ("N", "S") else "lon") if h else None,
        axis_final=None,
        errs=errs,
        notes=notes,
        src=j_line[start:end].strip(),
        start=start,
        end=end,
    )


# ---------- delimiters, fields, header ----------
_RE_DOT_DEC = re.compile(r"[0-9]\.[0-9]")
_RE_COMMA_DEC = re.compile(r"[0-9],[0-9]")
_RE_COMMA_UNIT = re.compile(r"[0-9],[0-9]+\s*[\"'°\u2033\u2032\u201d\u2019]")
_RE_COMMA_SPACE_NUM = re.compile(r"[0-9],[0-9]+\s+[-+]?[0-9]")


def detect_dec_comma(text: str, pref: str) -> bool:
    if pref == "dot":
        return False
    if pref == "comma":
        return True
    if _RE_DOT_DEC.search(text) or not _RE_COMMA_DEC.search(text):
        return False
    if "\t" in text or ";" in text:
        return True
    if _RE_COMMA_UNIT.search(text):
        return True
    if not re.search(r",\s", text) and _RE_COMMA_SPACE_NUM.search(text):
        return True
    return False


def detect_delim(lines: list[str], dec_comma: bool) -> Optional[str]:
    non_empty = [l for l in lines if l.strip()][:300]
    if not non_empty:
        return None
    n = len(non_empty)

    def frac(ch: str) -> float:
        return sum(1 for l in non_empty if ch in l) / n

    if frac("\t") >= 0.6:
        return "\t"
    if frac(";") >= 0.6:
        return ";"
    if frac("|") >= 0.6:
        return "|"
    if not dec_comma and frac(",") >= 0.6:
        return ","
    return None


def split_fields(line: str, d: str) -> list[str]:
    out: list[str] = []
    n = len(line)
    i = 0
    while True:
        j = i
        while j < n and line[j] == " ":
            j += 1
        if j < n and line[j] == '"':
            k = j + 1
            buf: list[str] = []
            closed = False
            while k < n:
                if line[k] == '"':
                    if k + 1 < n and line[k + 1] == '"':
                        buf.append('"')
                        k += 2
                        continue
                    e = k + 1
                    while e < n and line[e] == " ":
                        e += 1
                    if e >= n or line[e] == d:
                        closed = True
                        k = e
                        break
                    buf.append('"')
                    k += 1
                    continue
                buf.append(line[k])
                k += 1
            if closed:
                out.append("".join(buf))
                if k >= n:
                    break
                i = k + 1
                continue
        e = line.find(d, i)
        if e < 0:
            e = n
        out.append(line[i:e])
        if e >= n:
            break
        i = e + 1
    return out


def join_fields(fields: list[str]) -> tuple[str, list[tuple[int, int]]]:
    buf: list[str] = []
    spans: list[tuple[int, int]] = []
    cur_len = 0
    for i, f in enumerate(fields):
        if i:
            buf.append(" ")
            cur_len += 1
        spans.append((cur_len, cur_len + len(f)))
        buf.append(f)
        cur_len += len(f)
    return "".join(buf), spans


def name_key(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", s.strip().lower())


_LAT_NAME_RE = re.compile(r"(?:lat|latitude|y)(?:dms|dd|ddm|decimal|dec|wgs84|deg)?")
_LON_NAME_RE = re.compile(r"(?:lon|long|lng|longitude|x)(?:dms|dd|ddm|decimal|dec|wgs84|deg)?")
_ID_NAME_RE = re.compile(
    r"(?:id|name|point|pointid|pointname|pt|ptid|station|stn|well|wellname|wellid|label|code|no|num|number|fid|objectid|sample|sampleid|bh|borehole|site|siteid|ref|tag|key)"
)
_ID_SUFFIX_RE = re.compile(r"(?:id|name)$")


def is_lat_name(s: str) -> bool:
    return bool(_LAT_NAME_RE.fullmatch(name_key(s)))


def is_lon_name(s: str) -> bool:
    return bool(_LON_NAME_RE.fullmatch(name_key(s)))


def is_id_name(s: str) -> bool:
    k = name_key(s)
    return bool(_ID_NAME_RE.fullmatch(k) or _ID_SUFFIX_RE.search(k))


_CLEAN_ID_LABEL_RE = re.compile(r"\b(?:latitude|lat|longitude|long|lng|lon)\b\s*[:=]?", re.IGNORECASE)
_CLEAN_ID_TRIM_RE = re.compile(r"^[\s:=,;|]+|[\s:=,;|\-\u2013]+$")
_CLEAN_ID_SPACE_RE = re.compile(r"\s{2,}")


def clean_id(s: str) -> str:
    s = _CLEAN_ID_LABEL_RE.sub(" ", s)
    s = _CLEAN_ID_TRIM_RE.sub("", s)
    s = _CLEAN_ID_SPACE_RE.sub(" ", s)
    return s.strip()


# ---------- main ----------
def _opt_get(opt: Optional[dict[str, Any]], key: str, default: Any) -> Any:
    if not opt:
        return default
    return opt.get(key, default)


def convert(text: str, opt: Optional[dict[str, Any]] = None) -> ConvertResult:
    decimal_pref = _opt_get(opt, "decimal", "auto")
    id_mode = _opt_get(opt, "idMode", "auto")
    order_pref = _opt_get(opt, "order", "auto")

    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    dec_comma = detect_dec_comma(text, decimal_pref)
    delim = detect_delim(lines, dec_comma)
    ctx = {"dec_comma": dec_comma, "id_mode": id_mode}
    rows = [
        Row(
            line=i + 1,
            raw=raw,
            fields=[] if raw.strip() == "" else (split_fields(raw, delim) if delim else [raw]),
        )
        for i, raw in enumerate(lines)
    ]

    # first pass: tokenise + group
    for r in rows:
        if not r.fields:
            continue
        j_line, spans = join_fields(r.fields)
        r.J = j_line
        r.spans = spans
        r.from_idx = 0
        r.forced_id = None
        if id_mode == "first":
            if len(r.fields) > 1:
                r.forced_id = r.fields[0].strip()
                r.from_idx = spans[0][1]
            else:
                m = re.match(r"^\s*\S+", j_line)
                if m:
                    r.forced_id = m.group(0).strip()
                    r.from_idx = len(m.group(0))
        r.toks = tokenize(normalize(j_line), r.from_idx, dec_comma)
        r.g = group_row(r.toks)
        # a first word like E1, S12 or W3 is more likely an ID than a hemisphere + degrees
        t0 = r.toks[0] if len(r.toks) > 0 else None
        t1 = r.toks[1] if len(r.toks) > 1 else None
        t2 = r.toks[2] if len(r.toks) > 2 else None
        if (
            t0 is not None
            and t1 is not None
            and t0.t == "hemi"
            and t1.t == "num"
            and t1.start == t0.end
            and t1.int
            and not t1.unit
            and (t2 is None or t2.start > t1.end)
        ):
            alt = [Token(t="brk", start=t0.start, end=t1.end)] + r.toks[2:]
            ga = group_row(alt)

            def good_grp(g: RowGroup) -> bool:
                if g.mode == "plain":
                    return len(g.nums) >= 2
                assert_coords = g.coords or []
                return sum(1 for c in assert_coords if not c.bad and valid_window(c.nums, c.hemi.h if c.hemi else None)) >= 2

            if not good_grp(r.g) and good_grp(ga):
                r.toks = alt
                r.g = ga
        r.has_data = (len(r.g.nums) > 0) if r.g.mode == "plain" else (len(r.g.coords or []) > 0)
        r.status = "data" if r.has_data else "skip"

    # header: last text-only row before the first data row
    header: Optional[Row] = None
    first_data = next((i for i, r in enumerate(rows) if r.status == "data"), -1)
    limit = len(rows) if first_data < 0 else first_data
    for i in range(limit):
        if rows[i].status == "skip" and any(t.t in ("brk", "label") for t in rows[i].toks):
            header = rows[i]
    if header is not None:
        header.status = "header"

    # column mode from header names
    cm: Optional[dict[str, int]] = None
    if header is not None and delim:
        hf = header.fields
        la = [i for i, f in enumerate(hf) if is_lat_name(f)]
        lo = [i for i, f in enumerate(hf) if is_lon_name(f)]
        if len(la) == 1 and len(lo) == 1:
            cm = {"lat": la[0], "lon": lo[0], "id": -1, "h_lat": -1, "h_lon": -1}
            data_rows_cm = [r for r in rows if r.status == "data"]

            def is_hemi_col(idx: int, pat: re.Pattern[str]) -> bool:
                if not (0 <= idx < len(hf)) or not data_rows_cm:
                    return False
                matches = sum(
                    1 for r in data_rows_cm
                    if pat.fullmatch((r.fields[idx] if idx < len(r.fields) else "").strip())
                )
                return matches / len(data_rows_cm) >= 0.8

            ns_re = re.compile(r"[NSns]")
            ew_re = re.compile(r"[EWew]")
            for idx in (cm["lat"] + 1, cm["lat"] - 1):
                if idx != cm["lon"] and is_hemi_col(idx, ns_re):
                    cm["h_lat"] = idx
                    break
            for idx in (cm["lon"] + 1, cm["lon"] - 1):
                if idx != cm["lat"] and is_hemi_col(idx, ew_re):
                    cm["h_lon"] = idx
                    break
            used = {cm["lat"], cm["lon"], cm["h_lat"], cm["h_lon"]}
            if id_mode != "none":
                cm["id"] = next((i for i, f in enumerate(hf) if i not in used and is_id_name(f)), -1)
                if cm["id"] < 0 and id_mode == "first":
                    cm["id"] = 0
                if cm["id"] < 0 and 0 not in used and min(cm["lat"], cm["lon"]) > 0:
                    cm["id"] = 0

    # plain-number layout for the dataset
    plain_rows = [] if cm else [r for r in rows if r.status == "data" and r.g is not None and r.g.mode == "plain"]
    layout: Optional[dict[str, Any]] = None
    if plain_rows:
        def pick(allow_trail: bool, strict: bool, force: bool = False) -> Optional[dict[str, Any]]:
            best = None
            bc = 0
            for lyt in LAYOUTS:
                if force and not (lyt["k"] == 3 and lyt["c"] == 2):
                    continue
                cnt = sum(1 for r in plain_rows if r.g is not None and fit_layout(r.g.nums, lyt, allow_trail, strict, force))
                if cnt > bc:
                    bc = cnt
                    best = lyt
            return best

        layout = (
            pick(False, True)
            or (len(plain_rows) <= 2 and pick(False, False))
            or pick(False, False, True)
            or pick(True, True)
            or pick(True, False)
        )

    # second pass: choose coordinates per row
    for r in rows:
        if r.status != "data" or r.g is None:
            continue
        chosen: list[Coord] = []
        if cm:
            chosen = column_coords(r, cm, ctx)
        elif r.g.mode == "plain":
            w = None
            if layout:
                w = (
                    fit_layout(r.g.nums, layout, False, True)
                    or fit_layout(r.g.nums, layout, False, False)
                    or fit_layout(r.g.nums, layout, True, True)
                    or fit_layout(r.g.nums, layout, True, False)
                )
            if not w and layout and layout["k"] > 1:
                w = fit_layout(r.g.nums, layout, False, False, True)
            if not w:
                for lyt in LAYOUTS:
                    w = fit_layout(r.g.nums, lyt, False, True) or fit_layout(r.g.nums, lyt, True, True)
                    if w:
                        r.notes.append(f"Read as {lyt['name']}, unlike the other rows")
                        break
            if not w:
                r.status = "err"
                r.errs.append("Could not split these numbers into coordinates")
                continue
            chosen = [
                build_coord(RawCoord(nums=nums, units=[None] * len(nums), hemi=None, marker=False), r.J)
                for nums in w
            ]
        else:
            cs = r.g.coords or []
            sel = cs if len(cs) <= 2 else pick_pair(cs)
            chosen = [build_coord(c, r.J) for c in sel]
        r.coords = chosen
        if not chosen:
            r.status = "err"
            r.errs.append("No coordinate found")
            continue
        if not cm:
            cs_start = min(c.start for c in chosen)
            ce_end = max(c.end for c in chosen)
            id_and_extras(r, cs_start, ce_end, id_mode)

    # header names that contain a lat / lon word but were not used as columns (LONG_PSD93, Lat_ED50 ...)
    header_order: Optional[str] = None
    header_lat = ""
    header_lon = ""
    if header is not None and not cm:
        def words(f: str) -> list[str]:
            s1 = re.sub(r"([a-z])([A-Z])", r"\1 \2", f)
            s2 = re.sub(
                r"([A-Za-z])([0-9])|([0-9])([A-Za-z])",
                lambda m: f"{m.group(1) or m.group(3)} {m.group(2) or m.group(4)}",
                s1,
            )
            return [tok for tok in re.split(r"[^a-z0-9]+", s2.lower()) if tok]

        hf = header.fields
        la = [i for i, f in enumerate(hf) if any(w in ("lat", "latitude") for w in words(f))]
        lo = [i for i, f in enumerate(hf) if any(w in ("lon", "long", "lng", "longitude") for w in words(f))]
        if len(la) == 1 and len(lo) == 1 and la[0] != lo[0]:
            header_order = "lonlat" if lo[0] < la[0] else "latlon"
            header_lat = hf[la[0]].strip()
            header_lon = hf[lo[0]].strip()

    # dataset shape
    data_rows = [r for r in rows if r.coords]
    pairs = sum(1 for r in data_rows if r.coords is not None and len(r.coords) == 2)
    shape = "pair" if (cm or pairs >= len(data_rows) - pairs) else "single"

    # axis order for pairs without N/S/E/W
    order = "lonlat" if order_pref == "lonlat" else "latlon"
    order_note = ""
    if shape == "pair" and not cm and order_pref == "auto":
        bare = [
            r for r in data_rows
            if r.coords is not None and len(r.coords) == 2 and not r.coords[0].axis and not r.coords[1].axis
        ]
        a_over = sum(1 for r in bare if r.coords is not None and abs(to_float(r.coords[0].v)) > 90)
        b_over = sum(1 for r in bare if r.coords is not None and abs(to_float(r.coords[1].v)) > 90)
        if a_over > 0 and b_over == 0:
            order = "lonlat"
            order_note = "Values without N/S/E/W read as longitude, latitude (first value exceeds 90\xb0)"

    for r in data_rows:
        cs = r.coords or []
        if shape == "pair":
            if len(cs) != 2:
                r.status = "err"
                r.errs.append("Only one coordinate found on this line")
                continue
            if not cm:
                a, b = cs[0], cs[1]
                if a.axis and b.axis and a.axis == b.axis:
                    r.status = "err"
                    lbl = "latitudes (N/S)" if a.axis == "lat" else "longitudes (E/W)"
                    r.errs.append(f"Both values are {lbl}")
                    continue
                if a.axis:
                    lat_first = a.axis == "lat"
                elif b.axis:
                    lat_first = b.axis == "lon"
                else:
                    lat_first = order == "latlon"
                r.lat = a if lat_first else b
                r.lon = b if lat_first else a
                r.lon_first = not lat_first
            if r.lat is not None and r.lon is not None:
                r.lat.axis_final = "lat"
                r.lon.axis_final = "lon"
                if cmp_deg(r.lat.v, 90) > 0:
                    suffix = ". Check the column order" if (not r.lat.axis and not r.lon.axis) else ""
                    r.errs.append(f"Latitude {r.lat.src} is beyond 90\xb0{suffix}")
                if cmp_deg(r.lon.v, 180) > 0:
                    r.errs.append(f"Longitude {r.lon.src} is beyond 180\xb0")
                for c in (r.lat, r.lon):
                    r.errs.extend(c.errs)
                    r.notes.extend(c.notes)
        else:
            if len(cs) != 1:
                r.status = "err"
                r.errs.append("Two coordinates found; this list has one value per line")
                continue
            c = cs[0]
            r.single = c
            c.axis_final = c.axis
            limit_deg = 90 if c.axis == "lat" else 180
            if cmp_deg(c.v, limit_deg) > 0:
                r.errs.append(f"Value {c.src} is beyond {limit_deg}\xb0")
            r.errs.extend(c.errs)
            r.notes.extend(c.notes)
        r.status = "err" if r.errs else "ok"

    # duplicates and far-off points
    if shape == "pair":
        good = [r for r in rows if r.status == "ok"]
        by_id: dict[str, int] = {}
        by_pos: dict[str, int] = {}
        for r in good:
            if r.id:
                if r.id in by_id:
                    r.notes.append(f"Duplicate ID (also line {by_id[r.id]})")
                else:
                    by_id[r.id] = r.line
            if r.lat is not None and r.lon is not None:
                key = dd_str(r.lat.v, 9) + "," + dd_str(r.lon.v, 9)
                if key in by_pos:
                    r.notes.append(f"Same position as line {by_pos[key]}")
                else:
                    by_pos[key] = r.line
        if len(good) >= 4:
            la_vals = sorted(to_float(r.lat.v) for r in good if r.lat is not None)
            lo_vals = sorted(to_float(r.lon.v) for r in good if r.lon is not None)

            def med(arr: list[float]) -> float:
                m = len(arr)
                return arr[(m - 1) // 2] if m % 2 else (arr[m // 2 - 1] + arr[m // 2]) / 2.0

            m_lat = med(la_vals)
            m_lon = med(lo_vals)
            ds = [
                haversine(m_lat, m_lon, to_float(r.lat.v), to_float(r.lon.v))
                for r in good
                if r.lat is not None and r.lon is not None
            ]
            md = med(sorted(ds))
            lim = max(8 * md, 1.0)
            for r, d_km in zip(good, ds):
                if d_km > lim:
                    r.far = True
                    r.notes.append(f"{fmt_km(d_km)} from the middle of the other points; check for a typo")
    for r in rows:
        if r.status == "ok" and r.notes:
            r.status = "warn"

    # extra columns and names
    has_header = header is not None
    id_name = "ID"
    extra_cols: list[ExtraCol] = []
    extra_idx = sorted({e.idx for r in rows for e in r.extras})
    if cm:
        if cm["id"] >= 0 and header is not None and cm["id"] < len(header.fields):
            id_name = header.fields[cm["id"]].strip() or "ID"
    for k, idx in enumerate(extra_idx):
        name = ""
        if header is not None and delim and idx >= 0 and idx < len(header.fields):
            name = header.fields[idx].strip()
        extra_cols.append(ExtraCol(idx=idx, name=name or ("EXTRA" if len(extra_idx) == 1 else f"EXTRA_{k + 1}")))
    if header is not None and delim and not cm:
        idf = next((r for r in rows if r.id_idx is not None and r.id_idx >= 0), None)
        if idf is not None and idf.id_idx is not None and idf.id_idx < len(header.fields) and header.fields[idf.id_idx]:
            id_name = header.fields[idf.id_idx].strip() or "ID"

    # summary
    all_coords = [c for r in data_rows for c in (r.coords or [])]
    kinds = {"DMS": 0, "DDM": 0, "DD": 0}
    for c in all_coords:
        kinds[c.kind] += 1
    suggest = "DMS" if kinds["DD"] > kinds["DMS"] + kinds["DDM"] else "DD"
    req_dd, req_sec, req_min = 0, 0, 0
    for c in all_coords:
        d = c.dec
        dd = (d + 4) if c.kind == "DMS" else ((d + 2) if c.kind == "DDM" else d)
        sec = d if c.kind == "DMS" else ((d - 1) if c.kind == "DDM" else (d - 3))
        mn = (d + 2) if c.kind == "DMS" else (d if c.kind == "DDM" else (d - 1))
        req_dd = max(req_dd, dd)
        req_sec = max(req_sec, sec)
        req_min = max(req_min, mn)

    def clamp(x: int, a: int, b: int) -> int:
        return min(b, max(a, x))

    single_name = "VALUE"
    if shape == "single":
        ax = {r.coords[0].axis for r in data_rows if r.coords}
        if len(ax) == 1 and "lat" in ax:
            single_name = "LAT"
        elif len(ax) == 1 and "lon" in ax:
            single_name = "LON"

    def count_st(s: str) -> int:
        return sum(1 for r in rows if r.status == s)

    info = ConvertInfo(
        delim=delim,
        dec_comma=dec_comma,
        has_header=has_header,
        header=list(header.fields) if header is not None else None,
        column_mode=bool(cm),
        layout=layout["name"] if layout is not None else None,
        shape=shape,
        order=order,
        order_note=order_note,
        header_order=header_order,
        header_lat=header_lat,
        header_lon=header_lon,
        suggest=suggest,
        kinds=kinds,
        single_name=single_name,
        id_name=id_name,
        extra_cols=extra_cols,
        has_id=any(bool(r.id) for r in rows),
        auto=AutoPrecision(dd=clamp(req_dd, 6, 10), sec=clamp(req_sec, 2, 8), min=clamp(req_min, 4, 10)),
        counts=Counts(
            ok=count_st("ok"),
            warn=count_st("warn"),
            err=count_st("err"),
            skip=count_st("skip"),
            header=count_st("header"),
            data=len(data_rows) + sum(1 for r in rows if r.status == "err" and not r.coords),
        ),
        symbols=sum(1 for c in all_coords if c.marker and not c.colon),
        colon=sum(1 for c in all_coords if c.colon),
        packed=sum(1 for c in all_coords if c.packed),
        plain=sum(1 for c in all_coords if not c.marker and not c.packed),
        letters=sum(1 for c in all_coords if c.hemi),
        signs=sum(1 for c in all_coords if c.signed and not c.hemi),
        lon_first=sum(1 for r in rows if r.lon_first),
    )
    return ConvertResult(rows=rows, info=info)


def pick_pair(coords: list[RawCoord]) -> list[RawCoord]:
    def axis_of(c: RawCoord) -> Optional[str]:
        if not c.hemi:
            return None
        return "lat" if c.hemi.h in ("N", "S") else "lon"

    def ok(c: RawCoord) -> bool:
        return (not c.bad) and valid_window(c.nums, c.hemi.h if c.hemi else None)

    best = coords[:2]
    bs = -1e9
    for i in range(len(coords)):
        for j in range(i + 1, len(coords)):
            a = coords[i]
            b = coords[j]
            s = (10 if ok(a) else 0) + (10 if ok(b) else 0)
            xa = axis_of(a)
            xb = axis_of(b)
            if xa and xb:
                s += 10 if xa != xb else -30
            if a.marker == b.marker:
                s += 4
            if a.marker and b.marker:
                s += 2
            if j == i + 1:
                s += 3
            if len(a.nums) == len(b.nums):
                s += 2
            s -= i * 0.5
            if s > bs:
                bs = s
                best = [a, b]
    return best


def column_coords(r: Row, cm: dict[str, int], ctx: dict[str, Any]) -> list[Coord]:
    f = r.fields
    out: list[Coord] = []

    def one(idx: int, h_idx: int, axis: str) -> Optional[Coord]:
        s = "" if idx >= len(f) else f[idx]
        toks = tokenize(normalize(s), 0, ctx["dec_comma"])
        g = group_row(toks)
        if g.mode == "plain":
            cs = [RawCoord(nums=g.nums, units=[None] * len(g.nums), hemi=None, marker=False)] if 1 <= len(g.nums) <= 3 else []
        else:
            cs = g.coords or []
        if not cs:
            r.errs.append(f"No {'latitude' if axis == 'lat' else 'longitude'} value")
            return None
        c = build_coord(cs[0], s)
        if len(cs) > 1:
            c.errs.append(f"More than one value in the {'latitude' if axis == 'lat' else 'longitude'} column")
        if not c.hemi and h_idx >= 0:
            h = (f[h_idx] if h_idx < len(f) else "").strip().upper()
            if h in ("N", "S", "E", "W"):
                c.hemi = h
                c.axis = "lat" if h in ("N", "S") else "lon"
                if h in ("S", "W") and not c.v.neg:
                    c.v = ExactValue(neg=c.v.num != 0, num=c.v.num, den=c.v.den)
                c.src += " " + h
        if c.axis and c.axis != axis:
            c.errs.append(f"{c.hemi} found in the {'latitude' if axis == 'lat' else 'longitude'} column")
        c.axis = axis
        return c

    la = one(cm["lat"], cm["h_lat"], "lat")
    lo = one(cm["lon"], cm["h_lon"], "lon")
    if la is None or lo is None:
        return []
    r.lat = la
    r.lon = lo
    out.extend([la, lo])
    used = {cm["lat"], cm["lon"], cm["h_lat"], cm["h_lon"], cm["id"]}
    r.id = f[cm["id"]].strip() if (0 <= cm["id"] < len(f)) else ""
    for i, v in enumerate(f):
        if i not in used:
            r.extras.append(ExtraVal(idx=i, text=v.strip()))
    return out


def id_and_extras(r: Row, cs: int, ce: int, id_mode: str) -> None:
    j_line = r.J
    spans = r.spans
    fields = r.fields
    id_val = ""
    if len(fields) > 1:
        fi = next((i for i, (a, b) in enumerate(spans) if a <= cs <= b), -1)
        fe = next((i for i, (a, b) in enumerate(spans) if a <= ce <= b), -1)
        if fi < 0:
            fi = 0
        if fe < 0:
            fe = len(fields) - 1
        pre = [i for i in range(len(fields)) if i < fi]
        post = [i for i in range(len(fields)) if i > fe]
        lead = j_line[spans[fi][0]:cs].strip()
        if pre:
            id_val = fields[pre[0]].strip()
            r.id_idx = pre[0]
            for i in pre[1:]:
                r.extras.append(ExtraVal(idx=i, text=fields[i].strip()))
        elif lead:
            id_val = lead
        for i in post:
            r.extras.append(ExtraVal(idx=i, text=fields[i].strip()))
    else:
        id_val = j_line[:cs]
        tail = j_line[ce:].strip()
        if tail:
            r.extras.append(ExtraVal(idx=1, text=tail))
    if r.forced_id is not None:
        id_val = r.forced_id
    if id_mode == "none":
        if id_val.strip():
            r.extras.insert(0, ExtraVal(idx=-1, text=clean_id(id_val)))
        id_val = ""
    r.id = clean_id(id_val)


def haversine(la1: float, lo1: float, la2: float, lo2: float) -> float:
    earth_r = 6371.0088
    rad = math.pi / 180.0
    dla = (la2 - la1) * rad
    dlo = (lo2 - lo1) * rad
    a = math.sin(dla / 2.0) ** 2 + math.cos(la1 * rad) * math.cos(la2 * rad) * math.sin(dlo / 2.0) ** 2
    return 2.0 * earth_r * math.asin(min(1.0, math.sqrt(a)))


def fmt_km(km: float) -> str:
    if km >= 10:
        return f"{_js_round(km)} km"
    if km >= 1:
        val = Decimal(repr(km)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
        return f"{val} km"
    return f"{_js_round(km * 1000.0)} m"


# ---------- output ----------
DP_MAX = {"DD": 10, "DMS": 8, "DDM": 10}


def resolve_dp(res: ConvertResult, o: Optional[dict[str, Any]] = None) -> dict[str, int]:
    o = o or {}

    def one(v: Any, auto: int, max_dp: int) -> int:
        if v == "auto" or v is None or v == "":
            return auto
        try:
            n = _js_round(float(v))
        except (TypeError, ValueError):
            return auto
        if not (n >= 0):
            return auto
        return min(n, max_dp)

    return {
        "DD": one(o.get("ddDp", "auto"), res.info.auto.dd, DP_MAX["DD"]),
        "DMS": one(o.get("secDp", "auto"), res.info.auto.sec, DP_MAX["DMS"]),
        "DDM": one(o.get("minDp", "auto"), res.info.auto.min, DP_MAX["DDM"]),
    }


def resolve_formats(res: ConvertResult, o: Optional[dict[str, Any]] = None) -> list[str]:
    fmt = (o or {}).get("format", "auto")
    if fmt == "auto":
        return [res.info.suggest]
    if fmt == "DD+DMS":
        return ["DD", "DMS"]
    if fmt == "all":
        return ["DD", "DMS", "DDM"]
    return [fmt]


def quote_field(v: Any, d: str) -> str:
    if v is None or v == "":
        return ""
    s = str(v)
    if d in s or "\r" in s or "\n" in s or s[0] == '"' or (d == " " and " " in s):
        return '"' + s.replace('"', '""') + '"'
    return s


def build_table(res: ConvertResult, o: Optional[dict[str, Any]] = None) -> TableResult:
    o = o or {}
    fmts = resolve_formats(res, o)
    dp = resolve_dp(res, o)
    pair = res.info.shape == "pair"
    axes = ("lon", "lat") if (pair and o.get("order") == "lonlat") else (("lat", "lon") if pair else ("single",))
    ax_names = {"lat": "LAT", "lon": "LON", "single": res.info.single_name}
    cols: list[TableCol] = []
    if o.get("id", True) and res.info.has_id:
        cols.append(TableCol(h=res.info.id_name, f=lambda r: r.id))
    if o.get("source", False):
        for a in axes:
            cols.append(TableCol(h=f"{ax_names[a]}_SRC", f=lambda r, a=a: getattr(r, a).src if getattr(r, a) else ""))
    style = o.get("style", "sym")
    for fmt in fmts:
        for a in axes:
            cols.append(
                TableCol(
                    h=f"{ax_names[a]}_{fmt}",
                    f=lambda r, a=a, fmt=fmt: (
                        "" if (r.status == "err" or getattr(r, a) is None) else fmt_value(getattr(r, a), fmt, dp[fmt], style)
                    ),
                )
            )
    if o.get("extras", True) is not False:
        for ec in res.info.extra_cols:
            cols.append(
                TableCol(
                    h=ec.name,
                    f=lambda r, idx=ec.idx: next((x.text for x in r.extras if x.idx == idx), ""),
                )
            )

    lines: list[TableLine] = []
    header_mode = o.get("header", "match")
    want_header = header_mode == "on" or (header_mode == "match" and res.info.has_header)
    placed = False
    started = False
    if want_header and not res.info.has_header:
        lines.append(TableLine(kind="header"))
        placed = True
    for r in res.rows:
        if r.status == "header":
            if want_header and not placed:
                lines.append(TableLine(kind="header"))
                placed = True
            started = True
            continue
        if r.status in ("blank", "skip"):
            if started:
                lines.append(TableLine(kind="empty", r=r))
            continue
        started = True
        lines.append(TableLine(kind="row", r=r))
    if not any(ln.kind == "row" for ln in lines):
        lines.clear()
    return TableResult(cols=cols, lines=lines, fmts=fmts, dp=dp)


def to_text(tbl: TableResult, d: str) -> str:
    out: list[str] = []
    for ln in tbl.lines:
        if ln.kind == "header":
            out.append(d.join(quote_field(c.h, d) for c in tbl.cols))
        elif ln.kind == "empty":
            out.append("")
        elif ln.r is not None:
            out.append(d.join(quote_field(c.f(ln.r), d) for c in tbl.cols))
    return "\n".join(out)


def to_csv(tbl: TableResult) -> str:
    def q(v: Any) -> str:
        s = "" if v is None else str(v)
        if any(ch in s for ch in (',', '"', '\r', '\n')):
            return '"' + s.replace('"', '""') + '"'
        return s

    out = [",".join(q(c.h) for c in tbl.cols)]
    for ln in tbl.lines:
        if ln.kind == "row" and ln.r is not None:
            out.append(",".join(q(c.f(ln.r)) for c in tbl.cols))
    return "\ufeff" + "\r\n".join(out) + "\r\n"


def good_pairs(res: ConvertResult) -> list[Row]:
    if res.info.shape != "pair":
        return []
    return [r for r in res.rows if r.status in ("ok", "warn") and r.lat is not None and r.lon is not None]


def to_geojson(res: ConvertResult, o: Optional[dict[str, Any]] = None) -> str:
    dp = resolve_dp(res, o)
    feats: list[str] = []
    for r in good_pairs(res):
        assert_lat = r.lat
        assert_lon = r.lon
        if assert_lat is None or assert_lon is None:
            continue
        props: dict[str, Any] = {
            "id": r.id or None,
            "line": r.line,
            "lat_dd": dd_str(assert_lat.v, dp["DD"]),
            "lon_dd": dd_str(assert_lon.v, dp["DD"]),
            "lat_dms": fmt_dms(assert_lat.v, "lat", dp["DMS"], "sym"),
            "lon_dms": fmt_dms(assert_lon.v, "lon", dp["DMS"], "sym"),
        }
        for ec in res.info.extra_cols:
            e = next((x for x in r.extras if x.idx == ec.idx), None)
            props[ec.name] = e.text if e is not None else None
        lon_s = dd_str(assert_lon.v, dp["DD"])
        lat_s = dd_str(assert_lat.v, dp["DD"])
        props_s = json.dumps(props, ensure_ascii=False, separators=(",", ":"))
        feats.append(
            f'{{"type":"Feature","geometry":{{"type":"Point","coordinates":[{lon_s},{lat_s}]}},"properties":{props_s}}}'
        )
    return '{"type":"FeatureCollection","features":[\n' + ",\n".join(feats) + "\n]}\n"


def _xml_escape(s: Any) -> str:
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("'", "&apos;")
        .replace('"', "&quot;")
    )


def to_kml(res: ConvertResult, o: Optional[dict[str, Any]] = None, title: str = "") -> str:
    dp = resolve_dp(res, o)
    pm: list[str] = []
    for r in good_pairs(res):
        if r.lat is None or r.lon is None:
            continue
        name = _xml_escape(r.id or f"Line {r.line}")
        desc = _xml_escape(fmt_dms(r.lat.v, "lat", dp["DMS"], "sym") + "  " + fmt_dms(r.lon.v, "lon", dp["DMS"], "sym"))
        lon_s = dd_str(r.lon.v, dp["DD"])
        lat_s = dd_str(r.lat.v, dp["DD"])
        pm.append(
            f"  <Placemark><name>{name}</name><description>{desc}</description>"
            f"<Point><coordinates>{lon_s},{lat_s},0</coordinates></Point></Placemark>"
        )
    doc_name = _xml_escape(title or "Converted points")
    body = "\n".join(pm)
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<kml xmlns="http://www.opengis.net/kml/2.2">\n'
        "<Document>\n"
        f"  <name>{doc_name}</name>\n"
        f"{body}\n"
        "</Document>\n"
        "</kml>\n"
    )


# ---------- plugin convenience helpers (pure Python, no JS counterpart in Engine) ----------
EXAMPLE_TEXT = (
    "Wonder, Latitude, Longitude\n"
    "Great Pyramid of Giza, 29\xb0 58' 45.03\" N, 31\xb0 08' 03.69\" E\n"
    "Petra (Al-Khazneh), 30\xb0 19\u2032 19.63\u2033 N, 35\xb0 27\u2032 05.40\u2033 E\n"
    "Colosseum, 41\xb053'24.61\"N, 12\xb029'32.16\"E\n"
    "Taj Mahal, N 27 10 30.00, E 78 02 31.56\n"
    "Great Wall (Badaling), 40:21:25.00N, 116:00:25.00E\n"
    "Chichen Itza, 20\xb0 40.9770' N, 88\xb0 34.1142' W\n"
    "Machu Picchu, 130947.27S, 0723241.85W\n"
    "Christ the Redeemer, -22.951933, -43.210461\n"
    "Atlantis (bad test), 29\xb0 65' 10.00\" N, 31\xb0 08' 00.00\" E"
)


def ground_resolution(kind: str, dp: int) -> str:
    """Approximate ground resolution string at the equator for a decimal precision."""
    if kind == "DD":
        m = 111320.0 * (10.0 ** (-dp))
    elif kind == "DMS":
        m = 30.87 * (10.0 ** (-dp))
    else:
        m = 1855.3 * (10.0 ** (-dp))
    if m >= 1000.0:
        return "\u2248 " + (f"{round(m / 1000.0):.0f}" if m >= 10000.0 else f"{m / 1000.0:.1f}") + " km"
    if m >= 1.0:
        return "\u2248 " + (f"{round(m)}" if m >= 10.0 else f"{m:.1f}") + " m"
    mm = m * 1000.0
    if mm >= 1.0:
        return "\u2248 " + (f"{round(mm)}" if mm >= 10.0 else f"{mm:.1f}") + " mm"
    if mm >= 0.1:
        return f"\u2248 {mm:.2f} mm"
    return f"\u2248 {mm * 1000.0:.2g} \u00b5m"


def parse_single_coordinate(
    text: str,
    axis: Optional[str] = None,
    hemi_hint: Optional[str] = None,
    dec_comma: bool = False,
) -> tuple[Optional[Coord], list[str], list[str]]:
    """Parse one cell as a single coordinate (lat or lon), matching column_coords()."""
    s = "" if text is None else str(text)
    toks = tokenize(normalize(s), 0, dec_comma)
    g = group_row(toks)
    if g.mode == "plain":
        cs = [RawCoord(nums=g.nums, units=[None] * len(g.nums), hemi=None, marker=False)] if 1 <= len(g.nums) <= 3 else []
    else:
        cs = g.coords or []
    if not cs:
        label = "latitude" if axis == "lat" else ("longitude" if axis == "lon" else "coordinate")
        return None, [f"No {label} value"], []
    c = build_coord(cs[0], s)
    if len(cs) > 1:
        label = "latitude" if axis == "lat" else ("longitude" if axis == "lon" else "coordinate")
        c.errs.append(f"More than one value in the {label} column")
    if not c.hemi and hemi_hint is not None:
        h = hemi_hint.strip().upper()
        if h in ("N", "S", "E", "W"):
            c.hemi = h
            c.axis = "lat" if h in ("N", "S") else "lon"
            if h in ("S", "W") and not c.v.neg:
                c.v = ExactValue(neg=c.v.num != 0, num=c.v.num, den=c.v.den)
            c.src += " " + h
    if axis and c.axis and c.axis != axis:
        label = "latitude" if axis == "lat" else "longitude"
        c.errs.append(f"{c.hemi} found in the {label} column")
    final_axis = axis or c.axis
    c.axis_final = final_axis
    if final_axis == "lat" and cmp_deg(c.v, 90) > 0:
        c.errs.append(f"Latitude {c.src} is beyond 90\xb0")
    elif final_axis in ("lon", None) and cmp_deg(c.v, 180) > 0:
        label = "Longitude" if final_axis == "lon" else "Value"
        c.errs.append(f"{label} {c.src} is beyond 180\xb0")
    return c, list(c.errs), list(c.notes)


def parse_combined_coordinate(
    text: str,
    decimal: str = "auto",
    order: str = "auto",
) -> tuple[Optional[Coord], Optional[Coord], list[str], list[str]]:
    """Parse a single text cell containing both latitude and longitude."""
    s = "" if text is None else str(text).strip()
    if not s:
        return None, None, ["Empty coordinate value"], []
    res = convert(s, {"decimal": decimal, "idMode": "none", "order": order})
    data_rows = [r for r in res.rows if r.status in ("ok", "warn", "err")]
    if not data_rows:
        return None, None, ["No coordinates found"], []
    if len(data_rows) > 1:
        return None, None, ["Multiple coordinate lines found in one field"], []
    r = data_rows[0]
    if res.info.shape != "pair":
        return None, None, ["Only one coordinate found in combined field"], list(r.notes)
    return r.lat, r.lon, list(r.errs), list(r.notes)
