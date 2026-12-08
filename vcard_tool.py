#!/usr/bin/env python3
"""
Smiley's iCloud vCard Contacts Deduper
Renamed to 'vcard_tool.py' for command line ease.

Purpose: Clean up, de-duplicate and convert vCard (.vcf) contact exports.

Written by Claude (Anthropic's AI model) in collaboration with Rodger Koopman
at Smiley's Basement Software, who defined the requirements, tested it against
a real ~40,000-contact iCloud/Outlook export, and identified the junk patterns
and design decisions it handles.

Why it exists
-------------
Years of iCloud/Exchange syncing can turn a clean address book into tens of
thousands of entries: the same person repeated dozens of times, each copy
holding slightly different details, plus sync debris (Outlook "read-only"
boilerplate, ms-outlook:// links, runaway backslash escaping, directory-sync
audit notes). This tool merges the copies into one contact per person - keeping
every distinct phone, email, address and note - strips the debris, and exports
either a clean vCard 3.0 file (to re-import) or a CSV.

Features
--------
- Analyze: which fields exist, how often, what junk was found, what would merge
- Merge duplicates (shared email/phone, or same full name) into one contact
  with the union of all their details; refuses merges when names conflict and
  lists those pairs for manual review instead
- Repairs Outlook's runaway backslash escaping in every field
- Removes configurable junk from notes (see the pattern lists below)
- Tags people who have left an organization (category "Former Employee")
- Exports clean vCard 3.0 (Apple labels, photos kept) or CSV
- Optional independent verification of output with the vobject library
- Small Tkinter GUI that remembers your folder and options; full command line
  too

Usage
-----
GUI (no arguments):
    python3 vcard_tool.py

Command line:
    python3 vcard_tool.py analyze contacts.vcf [--report report.txt]
    python3 vcard_tool.py convert contacts.vcf -o contacts.csv    [options]
    python3 vcard_tool.py convert contacts.vcf -o cleaned.vcf     [options]
    python3 vcard_tool.py convert --help                          (all options)

The output format follows the -o extension (.vcf/.vcard = vCard, otherwise
CSV), or can be forced with --format. The input file is never modified.

Reads vCard 3.0, tolerates 2.1 and 4.0. Standard library only; the GUI uses
Tkinter (included with python.org installers; Homebrew: brew install
python-tk). vobject is optional: pip install vobject

License: [CHOOSE ONE, e.g. MIT - see LICENSE]
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import queue
import quopri
import re
import subprocess
import sys
import threading
import traceback
from collections import Counter, defaultdict
from copy import copy
from dataclasses import dataclass, field

# =====================================================================
# Cleanup rules - extend these lists as you find more junk.
# =====================================================================

def truncatable(phrase, keep):
    """Regex for `phrase`, or any cut-off version of it that still has the
    first `keep` characters. Outlook truncates long fields mid-word, leaving
    fragments like 'To make changes, tap the link above to edi'. Whitespace is
    flexible and commas are optional."""
    def tok(ch):
        return r"\s+" if ch.isspace() else (",?" if ch == "," else re.escape(ch))
    phrase = " ".join(phrase.split())
    tail = ""
    for ch in reversed(phrase[keep:]):
        tail = f"(?:{tok(ch)}{tail})?"
    return "".join(tok(c) for c in phrase[:keep]) + tail


_READ_ONLY = "This contact is read-only. To make changes, tap the link above to edit in Outlook."
_TO_MAKE = "To make changes, tap the link above to edit in Outlook."

# Removed from NOTE fields (case-insensitive, multi-line: ^ and $ match at each
# line). If nothing meaningful is left after removal, the note is dropped.
JUNK_NOTE_PATTERNS = [
    # Outlook read-only boilerplate, complete, anywhere in a line
    r"This\s+contact\s+is\s+read[\s-]*only\.?",
    r"To\s+make\s+changes,?\s+tap\s+the\s+link\s+above\s+to\s+edit\s+in\s+Outlook\.?",
    # ...or cut off by Outlook's field-length limit (fragment must end the line)
    r"^[ \t]*" + truncatable(_READ_ONLY, keep=len("This contact is")) + r"[ \t]*$",
    r"^[ \t]*" + truncatable(_TO_MAKE, keep=len("To make ch")) + r"[ \t]*$",
    # Note: \s* (zero or more spaces) is used between words because these
    # sync-generated notes often lose spaces ("Updatedby", "unusedfor").
    # Directory-sync stamps, e.g. "Updated by SailPoint on 09-Dec-2019"
    r"^[ \t]*Updated\s*by\s*[\w .-]{1,40}?\s+on\s+(?=[^\n]*\d)[\w ,:/.-]{4,40}?[ \t]*$",
    # SailPoint lines: "Created by SailPoint IdentityIQ at 09:15:00 EDT on ... from HR",
    # "Updated by SailPointon 29-Aug-2019". "Terminated by SailPoint ..." is deliberately
    # NOT listed: it records that the person left. Add "Terminated" here to drop it too.
    r"^[ \t]*(?:Created|Updated|Modified|Deleted|Disabled|Enabled)\s*by\s*SailPoint[^\n]*$",
    # A bare ticket number, optionally with a short tag: "RITM0123456 - ab", "INC0012345"
    r"^[ \t]*[A-Z]{2,6}\d{6,}\s*(?:[-:]\s*[\w.]{0,5})?[ \t]*$",
    # Script/ticket audit lines, e.g. "RITM0123456 - Updated by script Sync-Directory.ps1 to ..."
    r"^[ \t]*(?:[A-Z]{2,6}\d{5,}\s*[-:]\s*)?Updated\s*by\s*script\b[^\n]*$",
    # Inactive-account sweeps: "Account identified as stale/unused for 90 days by Find-..."
    r"^[ \t]*Account\s*identified\s*as\s*(?:stale|unused|inactive)\b[^\n]*$",
    # Any line attributed to an automation script: "... by Find-StaleAccounts.ps1"
    r"^[^\n]*by\s*[\w.-]+\.(?:ps1|psm1|vbs|bat|cmd|sh|py)\b[^\n]*$",
]

# Lines that are only filler: separators, or a bare date/timestamp with nothing
# after it. A note made up of nothing but filler is dropped; otherwise filler is
# only trimmed from the end (and separators from the start).
_TIME = r"(?:\s*\d{1,2}:\d{2}(?::\d{2})?\s*(?:am|pm)?)?"
FILLER_LINE_PATTERNS = [
    r"^[-_=*~.#•·\s]+$",
    # Tue 14 Jan 2020 16:50:  /  Tue14 Jan 2020 16:51:  /  September 30, 2020 14:58:  /  Sep 30, 202014:58:
    r"^(?:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?,?\s*)?"
    r"(?:\d{1,2}\s+[a-z]{3,9}\.?|[a-z]{3,9}\.?\s+\d{1,2}(?:st|nd|rd|th)?),?\s*\d{4}" + _TIME + r"\s*:?$",
    # 2020-09-30 14:58:   /   9/30/2020 2:58 PM
    r"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}" + _TIME + r"\s*:?$",
]

# Contacts whose notes match one of these get the category below, so people who
# have left an organization are easy to filter. Matched after notes are cleaned.
DEPARTED_NOTE_PATTERNS = [
    r"\bTerminated\s*by\b",       # "Terminated by SailPoint on 10-Aug-2020 ..."
]
DEPARTED_CATEGORY = "Former Employee"

# Any property whose value matches one of these is dropped, together with
# every other property in the same "itemN." group (e.g. its X-ABLabel).
JUNK_VALUE_PATTERNS = [
    r"^\s*ms-outlook:",
]

# Properties that are never exported (housekeeping / vendor noise).
NOISE_PROPS = {
    "VERSION", "PRODID", "REV", "LABEL", "SORT-STRING", "MAILER", "CLASS",
    "X-ABUID", "X-ABADR", "X-ABSHOWAS", "X-MS-OL-DESIGN",
    "X-MS-OL-DEFAULT-POSTAL-ADDRESS", "X-MS-CARDPICTURE",
}

# Embedded media. PHOTO can be kept in vCard output; the rest is dropped.
BINARY_PROPS = {"PHOTO", "LOGO", "SOUND", "KEY", "X-MS-CARDPICTURE"}

# TYPE values that add nothing to a label.
NOISE_TYPES = {"pref", "internet", "voice", "x400"}

# Ignored when comparing names ("Dr. John Smith Jr." == "John Smith").
HONORIFICS = {"dr", "mr", "mrs", "ms", "miss", "mx", "prof", "rev", "sir",
              "jr", "sr", "ii", "iii", "iv", "phd", "md", "esq", "dds", "cpa"}

KNOWN_PROPS = {
    "FN": "Display name", "N": "Structured name", "NICKNAME": "Nickname",
    "ORG": "Organization", "TITLE": "Job title", "ROLE": "Role",
    "EMAIL": "Email", "TEL": "Phone", "ADR": "Postal address",
    "LABEL": "Formatted address (duplicates ADR)", "URL": "Website / link",
    "BDAY": "Birthday", "ANNIVERSARY": "Anniversary", "NOTE": "Note",
    "CATEGORIES": "Groups / categories", "PHOTO": "Embedded photo",
    "UID": "Unique ID", "REV": "Last revision timestamp",
    "VERSION": "vCard version", "PRODID": "Exporting software",
    "IMPP": "Instant messaging",
    "X-ABLABEL": "Apple custom label for an itemN group",
    "X-ABDATE": "Apple custom date",
    "X-ABADR": "Apple address country code",
    "X-ABRELATEDNAMES": "Apple related person",
    "X-SOCIALPROFILE": "Social profile",
    "X-MS-OL-DESIGN": "Outlook card layout XML",
    "X-MS-CARDPICTURE": "Outlook picture",
}

ANNIV_PROPS = {"ANNIVERSARY", "X-ANNIVERSARY", "X-MS-ANNIVERSARY"}
HANDLED = {"FN", "N", "NICKNAME", "ORG", "TITLE", "ROLE", "EMAIL", "TEL", "ADR", "URL",
           "BDAY", "X-ABDATE", "CATEGORIES", "NOTE", "X-ABLABEL", "UID"} | ANNIV_PROPS

_JUNK_NOTE_RES = [re.compile(p, re.I | re.M) for p in JUNK_NOTE_PATTERNS]
_FILLER_RES = [re.compile(p, re.I) for p in FILLER_LINE_PATTERNS]
_SEPARATOR_RE = _FILLER_RES[0]
_JUNK_VALUE_RES = [re.compile(p, re.I) for p in JUNK_VALUE_PATTERNS]
_DEPARTED_RES = [re.compile(p, re.I) for p in DEPARTED_NOTE_PATTERNS]


@dataclass
class Options:
    clean_notes: bool = True          # unescape, strip boilerplate, drop junk-only notes
    drop_outlook_junk: bool = True    # ms-outlook:// links and their labels
    dedupe_values: bool = True        # same email/phone/address repeated in one contact
    merge_duplicates: bool = True     # combine duplicate contacts into one
    merge_name_only: bool = True      # ...also when only the full name matches
    conflicts_to_note: bool = True    # keep conflicting titles/birthdays/... in the note
    tag_departed: bool = True         # add DEPARTED_CATEGORY when a note says they left
    normalize_phones: bool = False    # US numbers -> +19195551234
    include_extras: bool = False      # CSV: unmapped fields (IM, social, X-...) as columns
    keep_photos: bool = True          # vCard output: keep contact photos
    drop_empty_columns: bool = True   # CSV
    skip_empty_records: bool = True   # no name, org, email, phone, address or URL
    dup_column: bool = False          # CSV: "Duplicate Group" column
    excel_bom: bool = True            # CSV: UTF-8 BOM so Excel shows accents correctly
    verify_vobject: bool = True       # independent check with the vobject library, if installed


# =====================================================================
# Parsing
# =====================================================================

@dataclass
class Prop:
    group: str
    name: str
    params: dict
    value: str
    line_no: int
    binary: bool = False


@dataclass
class Record:
    line_no: int
    props: list = field(default_factory=list)


def read_vcf_text(path):
    with open(path, "rb") as f:
        raw = f.read()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "UTF-16"
    try:
        return raw.decode("utf-8-sig"), "UTF-8"
    except UnicodeDecodeError:
        return raw.decode("cp1252", errors="replace"), "Windows-1252 (UTF-8 failed)"


def _is_qp(line):
    return "QUOTED-PRINTABLE" in line.split(":", 1)[0].upper()


def unfold(text):
    """Join folded lines (RFC 2425/6350) and quoted-printable soft breaks."""
    out = []
    qp_open = False
    for i, ln in enumerate(text.replace("\r\n", "\n").replace("\r", "\n").split("\n"), 1):
        if out and qp_open:
            out[-1][1] = out[-1][1][:-1] + ln
        elif out and ln[:1] in (" ", "\t"):
            out[-1][1] += ln[1:]
        elif ln.strip():
            out.append([i, ln])
        qp_open = bool(out) and out[-1][1].endswith("=") and _is_qp(out[-1][1])
    return out


def _split_outside_quotes(s, sep, maxsplit=-1):
    parts, cur, inq, n = [], [], False, 0
    for ch in s:
        if ch == '"':
            inq = not inq
        elif ch == sep and not inq and (maxsplit < 0 or n < maxsplit):
            parts.append("".join(cur))
            cur, n = [], n + 1
            continue
        cur.append(ch)
    parts.append("".join(cur))
    return parts


_ENCODING_WORDS = {"QUOTED-PRINTABLE", "BASE64", "B", "8BIT", "7BIT"}


def parse_line(line_no, line):
    hv = _split_outside_quotes(line, ":", 1)
    if len(hv) < 2:
        return None
    head, value = hv
    pieces = _split_outside_quotes(head, ";")
    tok = pieces[0].strip()
    group = ""
    if "." in tok:
        group, tok = tok.rsplit(".", 1)
    name = tok.upper()
    params = defaultdict(list)
    for pc in pieces[1:]:
        pc = pc.strip()
        if not pc:
            continue
        if "=" in pc:
            k, v = pc.split("=", 1)
            k = k.strip().upper()
        elif pc.upper() in _ENCODING_WORDS:          # vCard 2.1 bare encoding
            k, v = "ENCODING", pc
        else:                                        # vCard 2.1 bare type
            k, v = "TYPE", pc
        for item in _split_outside_quotes(v, ","):
            item = item.strip().strip('"')
            if item:
                params[k].append(item.lower() if k == "TYPE" else item)
    p = Prop(group, name, dict(params), value, line_no)
    enc = (params.get("ENCODING") or [""])[0].upper()
    if enc in ("B", "BASE64") or name in BINARY_PROPS or value.lower().startswith("data:"):
        p.binary = True
    elif enc == "QUOTED-PRINTABLE":
        data = quopri.decodestring(value.encode("utf-8"))
        charset = (params.get("CHARSET") or ["utf-8"])[0]
        try:
            p.value = data.decode(charset, errors="replace")
        except LookupError:
            p.value = data.decode("utf-8", errors="replace")
    return p


def parse_vcf(path):
    text, enc = read_vcf_text(path)
    records, warnings = [], Counter()
    cur, depth = None, 0
    for line_no, line in unfold(text):
        p = parse_line(line_no, line)
        if p is None:
            warnings["unparseable lines (no ':')"] += 1
            continue
        tag = p.value.strip().upper()
        if p.name == "BEGIN" and tag == "VCARD":
            depth += 1
            if depth == 1:
                cur = Record(line_no)
                continue
        elif p.name == "END" and tag == "VCARD":
            depth = max(depth - 1, 0)
            if depth == 0 and cur is not None:
                records.append(cur)
                cur = None
                continue
        if cur is None:
            warnings["lines outside any vCard"] += 1
            continue
        cur.props.append(p)
    if cur is not None:
        records.append(cur)
        warnings["vCard missing END:VCARD"] += 1
    return records, enc, warnings


# =====================================================================
# Value helpers
# =====================================================================

_ESC_RE = re.compile(r"\\(.)", re.S)
_RESIDUAL_ESC_RE = re.compile(r"\\[nN,;:\\]")


def unescape(s):
    return _ESC_RE.sub(lambda m: "\n" if m.group(1) in "nN" else m.group(1), s)


def split_unescaped(s, sep=";"):
    parts, cur, i = [], [], 0
    while i < len(s):
        c = s[i]
        if c == "\\" and i + 1 < len(s):
            cur.append(s[i:i + 2])
            i += 2
            continue
        if c == sep:
            parts.append("".join(cur))
            cur = []
        else:
            cur.append(c)
        i += 1
    parts.append("".join(cur))
    return parts


def apple_label(s):
    m = re.match(r"^_\$!<(.+?)>!\$_$", (s or "").strip())
    return m.group(1) if m else (s or "").strip()


_RUNAWAY_RE = re.compile(r"\\{3,}")


def deep_unescape(s):
    """Undo any number of escaping layers. Outlook re-escapes on every sync, so
    '\\,' grows to hundreds of backslashes; each pass halves them. Any backslash
    left over (e.g. where Outlook truncated the field mid-run) is removed."""
    s = unescape(s)
    for _ in range(64):
        if not _RESIDUAL_ESC_RE.search(s):
            break
        s = unescape(s)
    return s.replace("\\", "")


def clean_struct(raw):
    """Deep-clean a possibly structured raw value and re-escape it for vCard output."""
    return ";".join(esc(deep_unescape(x).strip()) for x in split_unescaped(raw))


def _squash(s):
    """Comparison key that ignores case and all whitespace."""
    return re.sub(r"\s+", "", s).casefold()


def _is_filler(line):
    return any(rx.match(line) for rx in _FILLER_RES)


def clean_note(raw):
    """Return (cleaned_text, boilerplate_hits)."""
    s = deep_unescape(raw).replace("\r\n", "\n").replace("\r", "\n")
    hits = 0
    for rx in _JUNK_NOTE_RES:
        s, k = rx.subn("", s)
        hits += k
    lines, seen = [], {}
    for ln in s.split("\n"):
        ln = re.sub(r"[ \t\u00a0]+", " ", ln).strip()
        if ln:
            key = _squash(ln)                # repeated line, even if spacing differs
            if key in seen:
                i = seen[key]
                if ln.count(" ") > lines[i].count(" "):
                    lines[i] = ln            # keep the better-spaced copy
                continue
            seen[key] = len(lines)
        lines.append(ln)
    content = [ln for ln in lines if ln and not _is_filler(ln)]
    if not content or not re.search(r"\w", " ".join(content)):
        return "", hits
    while lines and (not lines[-1] or _is_filler(lines[-1])):
        lines.pop()
    while lines and (not lines[0] or _SEPARATOR_RE.match(lines[0])):
        lines.pop(0)
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lines)).strip(), hits


_EXT_RE = re.compile(r"\s*(?:ext\.?|extension|x|#)\s*(\d+)\s*$", re.I)


def _split_ext(v):
    m = _EXT_RE.search(v)
    return (v[:m.start()], m.group(1)) if m else (v, "")


def phone_key(v):
    d = re.sub(r"\D", "", _split_ext(v)[0])
    return d[-10:] if len(d) >= 10 else d


def normalize_phone(v):
    """E.164 for numbers that are unambiguous; everything else left as-is.
    Bare 10-digit numbers are treated as US only if they look like one
    (area code 2-9), so e.g. a Dutch 06... number is not mangled."""
    s, ext = _split_ext(v.strip())
    s = s.strip()
    d = re.sub(r"\D", "", s)
    if s.startswith("+") and len(d) >= 7:
        out = "+" + d
    elif s.startswith("00") and len(d) > 9:
        out = "+" + d[2:]
    elif len(d) == 10 and d[0] in "23456789":
        out = "+1" + d
    elif len(d) == 11 and d[0] == "1" and d[1] in "23456789":
        out = "+" + d
    else:
        return v.strip()
    return out + (f" x{ext}" if ext else "")


def normalize_date(s):
    s = (s or "").strip()
    m = re.match(r"^(\d{4})-?(\d{2})-?(\d{2})", s)
    if m:
        y, mo, d = m.groups()
        return f"--{mo}-{d}" if y == "1604" else f"{y}-{mo}-{d}"   # 1604 = Apple "no year"
    m = re.match(r"^--(\d{2})-?(\d{2})", s)
    if m:
        return f"--{m.group(1)}-{m.group(2)}"
    return s


def name_tokens(s):
    toks = re.sub(r"[^\w]+", " ", (s or "").casefold()).split()
    return [t for t in toks if t not in HONORIFICS]


def name_key(s):
    return " ".join(name_tokens(s))


def names_compatible(a, b):
    """Could these two names belong to the same person/entity?
    'Jane Doe' ~ 'Jane A. Doe' ~ 'Dr. Jane Doe' ~ 'J. Doe'; 'Bill Smith' !~ 'William Smith'."""
    ta, tb = name_tokens(a), name_tokens(b)
    if not ta or not tb or ta == tb:
        return True
    fa, fb = {t for t in ta if len(t) > 1}, {t for t in tb if len(t) > 1}
    if fa and fb and (fa <= fb or fb <= fa):
        return True
    return ta[-1] == tb[-1] and ta[0][0] == tb[0][0] and (len(ta[0]) == 1 or len(tb[0]) == 1)


def _short(s, n=50):
    s = " ".join(str(s).split())
    return s if len(s) <= n else s[: n - 1] + "…"


def _norm(s):
    return re.sub(r"\W", "", s or "").casefold()


# =====================================================================
# Contact model
# =====================================================================

@dataclass
class Field:
    value: object                  # str, or tuple of 7 strings for ADR
    types: list = field(default_factory=list)
    label: str = ""                # raw X-ABLabel text, e.g. "_$!<HomePage>!$_"
    pref: bool = False
    key: str = ""                  # normalized value used for de-duplication
    name: str = ""                 # original property name
    params: dict = field(default_factory=dict)
    raw: str = ""                  # original (escaped) value, for re-emitting as-is

    def label_text(self):
        return apple_label(self.label) if self.label else ", ".join(self.types)


@dataclass
class Contact:
    sources: list = field(default_factory=list)   # line numbers of the original vCards
    fn: str = ""
    n: tuple = ("", "", "", "", "")               # family, given, additional, prefix, suffix
    org: list = field(default_factory=list)
    title: str = ""
    role: str = ""
    nicknames: list = field(default_factory=list)
    categories: list = field(default_factory=list)
    emails: list = field(default_factory=list)
    phones: list = field(default_factory=list)
    addrs: list = field(default_factory=list)
    urls: list = field(default_factory=list)
    bday: Field | None = None
    anniv: Field | None = None
    dates: list = field(default_factory=list)     # other labelled dates
    notes: list = field(default_factory=list)
    extras: list = field(default_factory=list)    # unmapped properties
    photo: Prop | None = None
    uid: str = ""
    alt: list = field(default_factory=list)       # conflicting values kept during merge
    dup_tag: str = ""

    def person_name(self):
        if self.fn:
            return self.fn
        fam, giv, add, pre, suf = self.n
        return " ".join(x for x in (pre, giv, add, fam, suf) if x)

    def match_name(self):
        return self.person_name() or (self.org[0] if self.org else "")

    def display_name(self):
        return (self.match_name() or (self.emails[0].value if self.emails else "")
                or (self.phones[0].value if self.phones else ""))

    def richness(self):
        return (bool(self.fn) + any(self.n) + bool(self.org) + bool(self.title)
                + len(self.emails) + len(self.phones) + len(self.addrs) + len(self.urls)
                + len(self.notes) + bool(self.bday) + len(self.extras) + bool(self.photo))

    def note_text(self, opts):
        parts = list(self.notes)
        if opts.conflicts_to_note and self.alt:
            parts.append("Merged alternate values:\n" + "\n".join(self.alt))
        return "\n\n".join(parts)


def _is_pref(p):
    return "pref" in p.params.get("TYPE", []) or "PREF" in p.params


def _subsumes(a, b):
    """Address a contains every non-empty component of address b. For the
    street lines, a truncated version ('100 Main St' vs '100 Main St, Suite 4')
    counts as contained."""
    for i, (x, y) in enumerate(zip(a, b)):
        nx, ny = _norm(x), _norm(y)
        if not ny or nx == ny:
            continue
        if i in (1, 2) and len(ny) >= 6 and nx.startswith(ny):
            continue
        return False
    return True


def add_field(lst, f, dedupe=True, stats=None, stat_key=None):
    """Append f to lst unless it duplicates an entry; when it does, keep the
    fuller value and fill in any missing label/type from the other copy."""
    if dedupe:
        for i, g in enumerate(lst):
            same = g.key == f.key
            if not same and f.name == "ADR" == g.name:
                if _subsumes(f.value, g.value) and not _subsumes(g.value, f.value):
                    f.label, f.types, f.pref = f.label or g.label, f.types or g.types, f.pref or g.pref
                    lst[i] = f
                    lst[:] = [h for h in lst if h is f or not (h.name == "ADR" and _subsumes(f.value, h.value))]
                    same = None
                else:
                    same = _subsumes(g.value, f.value)
            if same is None or same:
                if same:
                    g.label, g.types, g.pref = g.label or f.label, g.types or f.types, g.pref or f.pref
                if stats is not None and stat_key:
                    stats[stat_key] += 1
                return
    lst.append(f)


def add_note(notes, s):
    """Add a note unless it's already contained in an existing one."""
    k = _squash(s)
    for i, x in enumerate(notes):
        xk = _squash(x)
        if k in xk:
            return
        if xk in k:
            notes[i] = s
            return
    notes.append(s)


def clean_record(rec, opts, stats):
    drop_groups, kept = set(), []
    for p in rec.props:
        if p.binary and p.name != "PHOTO":
            stats["other embedded media dropped"] += 1
            continue
        if not p.binary and opts.drop_outlook_junk and any(rx.search(p.value) for rx in _JUNK_VALUE_RES):
            stats["ms-outlook:// links dropped"] += 1
            if p.group:
                drop_groups.add(p.group.lower())
            continue
        if not p.binary and _RUNAWAY_RE.search(p.value):
            stats["fields with runaway backslashes repaired"] += 1
        if p.name != "X-ABLABEL" and not re.sub(r"[;,\s\\]", "", p.value):
            stats["empty fields dropped"] += 1
            continue
        kept.append(p)
    kept = [p for p in kept if not (p.group and p.group.lower() in drop_groups)]
    live = {p.group.lower() for p in kept if p.group and p.name != "X-ABLABEL"}
    out = []
    for p in kept:
        if p.name == "X-ABLABEL" and (not p.group or p.group.lower() not in live):
            stats["orphaned labels dropped"] += 1
            continue
        out.append(p)
    return out


def build_contact(props, line_no, opts, stats):
    labels = {p.group.lower(): deep_unescape(p.value).strip()
              for p in props if p.name == "X-ABLABEL" and p.group}
    c = Contact(sources=[line_no])
    dd, sk = opts.dedupe_values, "duplicate values merged within a contact"

    def mk(p, value, key):
        types = []
        for t in p.params.get("TYPE", []):
            if t not in NOISE_TYPES and t not in types:
                types.append(t)
        return Field(value=value, types=types, pref=_is_pref(p), key=key, name=p.name,
                     label=labels.get(p.group.lower(), "") if p.group else "",
                     params=p.params, raw=clean_struct(p.value))

    def add_unique(lst, raw):
        for v in split_unescaped(raw, ","):
            v = deep_unescape(v).strip()
            if v and v.casefold() not in (x.casefold() for x in lst):
                lst.append(v)

    for p in sorted(props, key=lambda p: not _is_pref(p)):   # preferred values first
        nm, text = p.name, deep_unescape(p.value).strip()
        if nm == "PHOTO":
            if c.photo is None or len(p.value) > len(c.photo.value):
                c.photo = p
        elif nm == "FN":
            c.fn = c.fn or text
        elif nm == "N":
            if not any(c.n):
                c.n = tuple(([deep_unescape(x).strip() for x in split_unescaped(p.value)] + [""] * 5)[:5])
        elif nm == "ORG":
            if not c.org:
                parts = [deep_unescape(x).strip() for x in split_unescaped(p.value)]
                while parts and not parts[-1]:
                    parts.pop()
                c.org = parts
        elif nm == "TITLE":
            c.title = c.title or text
        elif nm == "ROLE":
            c.role = c.role or text
        elif nm == "UID":
            c.uid = c.uid or text
        elif nm == "NICKNAME":
            add_unique(c.nicknames, p.value)
        elif nm == "CATEGORIES":
            add_unique(c.categories, p.value)
        elif nm == "EMAIL":
            v = text[7:] if text.lower().startswith("mailto:") else text
            add_field(c.emails, mk(p, v, v.lower()), dd, stats, sk)
        elif nm == "TEL":
            v = text[4:] if text.lower().startswith("tel:") else text
            k = phone_key(v) or v
            add_field(c.phones, mk(p, normalize_phone(v) if opts.normalize_phones else v, k), dd, stats, sk)
        elif nm == "ADR":
            parts = tuple(([deep_unescape(x).strip() for x in split_unescaped(p.value)] + [""] * 7)[:7])
            if any(parts):
                add_field(c.addrs, mk(p, parts, "|".join(_norm(x) for x in parts)), dd, stats, sk)
        elif nm == "URL":
            add_field(c.urls, mk(p, text, text.lower().rstrip("/")), dd, stats, sk)
        elif nm == "BDAY":
            if c.bday is None:
                c.bday = mk(p, normalize_date(text), normalize_date(text))
        elif nm in ANNIV_PROPS or nm == "X-ABDATE":
            f = mk(p, normalize_date(text), normalize_date(text))
            if (nm != "X-ABDATE" or apple_label(f.label).lower() == "anniversary") and c.anniv is None:
                c.anniv = f
            else:
                f.key = apple_label(f.label).casefold() + "|" + f.key
                add_field(c.dates, f)
        elif nm == "NOTE":
            if opts.clean_notes:
                s, hits = clean_note(p.value)
                if hits:
                    stats["notes containing Outlook read-only boilerplate"] += 1
                if not s:
                    stats["notes dropped (nothing legitimate left)"] += 1
                    continue
                if s != unescape(p.value).strip():
                    stats["notes cleaned"] += 1
            else:
                s = text
            add_note(c.notes, s)
        elif nm in NOISE_PROPS or nm == "X-ABLABEL":
            continue
        else:
            add_field(c.extras, mk(p, text, nm + "|" + text.casefold()))

    # A company card (Apple X-ABShowAs:COMPANY) carries the company name in FN;
    # treat it as having no person name so it stays a company card.
    show_as = next((unescape(p.value).strip().upper() for p in props if p.name == "X-ABSHOWAS"), "")
    if show_as == "COMPANY" and c.org and not any(c.n) and c.fn.casefold() == c.org[0].casefold():
        c.fn = ""
    if opts.skip_empty_records and not (c.match_name() or c.emails or c.phones or c.addrs or c.urls):
        return None
    if not c.person_name():
        stats["contacts with no person name (shown by org/email/phone)"] += 1
    return c


# =====================================================================
# Duplicate detection and merging
# =====================================================================

def find_duplicate_groups(contacts, name_only=True):
    """Cluster contacts that share an email, phone or (optionally) full name.
    A merge is refused when the names involved can't be the same person;
    those pairs come back as 'review' items instead.
    Returns (groups=[(indices, reasons)], review=[(i, j, reason)])."""
    n = len(contacts)
    parent = list(range(n))
    names = [{contacts[i].match_name()} - {""} for i in range(n)]
    reasons = [set() for _ in range(n)]

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    keys = defaultdict(list)
    for i, c in enumerate(contacts):
        for f in c.emails:
            keys[("email", f.key)].append(i)
        for f in c.phones:
            if len(f.key) >= 7:
                keys[("phone", f.key)].append(i)
        nk = name_key(c.match_name())
        if nk:
            keys[("name", nk)].append(i)

    review, seen_pairs = [], set()
    order = sorted(keys.items(), key=lambda kv: kv[0][0] == "name")   # email/phone first
    for (kind, val), idxs in order:
        idxs = list(dict.fromkeys(idxs))
        for j in idxs[1:]:
            i0 = idxs[0]
            a, b = find(i0), find(j)
            if a == b:
                continue
            compatible = all(names_compatible(x, y) for x in names[a] for y in names[b])
            if kind == "name" and not name_only:
                ok, why = False, "same name (name-only merging is off)"
            elif kind == "name" and len(val.split()) < 2:
                ok, why = False, "same one-word name"
            elif not compatible:
                ok, why = False, f"same {kind}, different names"
            else:
                ok, why = True, f"same {kind}"
            if ok:
                parent[b] = a
                names[a] |= names[b]
                reasons[a] |= reasons[b] | {why}
            elif (i0, j) not in seen_pairs:
                seen_pairs.add((i0, j))
                review.append((i0, j, why))

    clusters = defaultdict(list)
    for i in range(n):
        clusters[find(i)].append(i)
    groups = [(g, sorted(reasons[r])) for r, g in clusters.items() if len(g) > 1]
    review = [(i, j, w) for i, j, w in review if find(i) != find(j)]
    return groups, review


def merge_group(cs):
    """Combine several contacts into one, keeping every distinct value."""
    cs = sorted(cs, key=lambda c: c.richness(), reverse=True)
    m = Contact(sources=sorted(s for c in cs for s in c.sources))

    def scalar(values, label, same=lambda a, b: a.casefold() == b.casefold()):
        chosen = ""
        for v in values:
            if not v:
                continue
            if not chosen:
                chosen = v
            elif not same(chosen, v):
                m.alt.append(f"{label}: {v}")
        return chosen

    def token_subset(a, b):
        ta, tb = set(name_tokens(a)), set(name_tokens(b))
        return ta <= tb or tb <= ta

    named = [c for c in cs if c.person_name()]
    if named:
        best = max(named, key=lambda c: (len(name_tokens(c.person_name())),
                                         len(c.person_name()), any(c.n)))
        m.fn = best.fn
        m.n = best.n if any(best.n) else next((c.n for c in named if any(c.n)), m.n)
        if not m.fn and not any(m.n):
            m.fn = best.person_name()
        for c in named:
            if not token_subset(c.person_name(), best.person_name()):
                m.alt.append(f"Also listed as: {c.person_name()}")

    orgs = [c.org for c in cs if c.org]
    if orgs:
        m.org = max(orgs, key=lambda o: (len(name_tokens(" ".join(o))), len(o)))
        for o in orgs:
            if not token_subset(" ".join(o), " ".join(m.org)):
                m.alt.append(f"Organization: {' / '.join(x for x in o if x)}")
    m.title = scalar([c.title for c in cs], "Title")
    m.role = scalar([c.role for c in cs], "Role")
    m.uid = next((c.uid for c in cs if c.uid), "")

    for attr, label in (("bday", "Birthday"), ("anniv", "Anniversary")):
        fs = [getattr(c, attr) for c in cs if getattr(c, attr)]
        if fs:
            setattr(m, attr, fs[0])
            for f in fs[1:]:
                if f.key != fs[0].key:
                    m.alt.append(f"{label}: {f.value}")

    for c in cs:
        for v in c.nicknames:
            if v.casefold() not in (x.casefold() for x in m.nicknames):
                m.nicknames.append(v)
        for v in c.categories:
            if v.casefold() not in (x.casefold() for x in m.categories):
                m.categories.append(v)
        for attr in ("emails", "phones", "addrs", "urls", "dates", "extras"):
            for f in getattr(c, attr):
                add_field(getattr(m, attr), copy(f))
        for s in c.notes:
            add_note(m.notes, s)
        if c.photo is not None and (m.photo is None or len(c.photo.value) > len(m.photo.value)):
            m.photo = c.photo
    m.alt = list(dict.fromkeys(m.alt))
    return m


@dataclass
class Result:
    path: str
    encoding: str
    records: int
    contacts: list
    stats: Counter
    warnings: Counter
    merges: list          # [(merged contact, [names before], reasons)]
    review: list          # [(name a, name b, reason)]
    groups_unmerged: int


def process(path, opts):
    records, enc, warnings = parse_vcf(path)
    stats, contacts = Counter(), []
    for rec in records:
        c = build_contact(clean_record(rec, opts, stats), rec.line_no, opts, stats)
        if c is None:
            stats["empty contacts skipped"] += 1
        else:
            contacts.append(c)

    groups, review = find_duplicate_groups(contacts, opts.merge_name_only)
    owner = list(contacts)
    merges = []
    if opts.merge_duplicates and groups:
        gid = {i: g for g, (idxs, _) in enumerate(groups) for i in idxs}
        built, final = {}, []
        for i, c in enumerate(contacts):
            if i not in gid:
                final.append(c)
                continue
            g = gid[i]
            if g not in built:
                idxs, why = groups[g]
                m = merge_group([contacts[j] for j in idxs])
                built[g] = m
                final.append(m)
                merges.append((m, [contacts[j].display_name() for j in idxs], why))
                if m.alt:
                    stats["merged contacts with conflicting values kept"] += 1
            owner[i] = built[g]
        stats["duplicate contacts merged away"] = len(contacts) - len(final)
    else:
        final = contacts
        for n_, (idxs, _) in enumerate(groups, 1):
            for i in idxs:
                contacts[i].dup_tag = f"D{n_}"

    if opts.tag_departed:
        for c in final:
            if any(rx.search(n) for n in c.notes for rx in _DEPARTED_RES):
                if DEPARTED_CATEGORY.casefold() not in (x.casefold() for x in c.categories):
                    c.categories.append(DEPARTED_CATEGORY)
                    stats[f"contacts tagged '{DEPARTED_CATEGORY}'"] += 1

    review_out = []
    for n_, (i, j, why) in enumerate(review, 1):
        review_out.append((contacts[i].display_name(), contacts[j].display_name(), why))
        for k in (i, j):
            tags = [t for t in owner[k].dup_tag.split(", ") if t]
            if f"R{n_}" not in tags:
                owner[k].dup_tag = ", ".join(tags + [f"R{n_}"])
    return Result(path, enc, len(records), final, stats, warnings, merges, review_out,
                  0 if opts.merge_duplicates else len(groups))


# =====================================================================
# CSV output
# =====================================================================

def contact_row(c, opts):
    pre_fam = c.n
    fam, giv, add, pre, suf = pre_fam
    row = {
        "Full Name": c.display_name(), "Prefix": pre, "First Name": giv, "Middle Name": add,
        "Last Name": fam, "Suffix": suf, "Nickname": "; ".join(c.nicknames),
        "Organization": c.org[0] if c.org else "",
        "Department": " / ".join(x for x in c.org[1:] if x),
        "Title": c.title, "Role": c.role,
        "Birthday": c.bday.value if c.bday else "",
        "Anniversary": c.anniv.value if c.anniv else "",
        "Other Dates": "; ".join(f"{f.label_text()}: {f.value}" if f.label_text() else f.value
                                 for f in c.dates),
        "Categories": "; ".join(c.categories), "Note": c.note_text(opts),
        "Merged Records": str(len(c.sources)) if len(c.sources) > 1 else "",
        "Duplicate Group": c.dup_tag,
    }
    for i, f in enumerate(c.emails, 1):
        row[f"Email {i}"], row[f"Email {i} Label"] = f.value, f.label_text()
    for i, f in enumerate(c.phones, 1):
        row[f"Phone {i}"], row[f"Phone {i} Label"] = f.value, f.label_text()
    for i, f in enumerate(c.addrs, 1):
        pobox, ext, street, city, region, postal, country = f.value
        row.update({
            f"Address {i} Label": f.label_text(), f"Address {i} Street": street,
            f"Address {i} Extended": ext, f"Address {i} PO Box": pobox,
            f"Address {i} City": city, f"Address {i} Region": region,
            f"Address {i} Postal Code": postal, f"Address {i} Country": country,
        })
    for i, f in enumerate(c.urls, 1):
        row[f"Website {i}"], row[f"Website {i} Label"] = f.value, f.label_text()
    if opts.include_extras:
        bucket = defaultdict(list)
        for f in c.extras:
            lab = f.label_text()
            bucket[f.name].append(f"{lab}: {f.value}" if lab else f.value)
        for k, vs in bucket.items():
            row[k] = " | ".join(dict.fromkeys(vs))
    return row


def write_csv(contacts, out_path, opts):
    rows = [contact_row(c, opts) for c in contacts]
    mx = lambda attr: max((len(getattr(c, attr)) for c in contacts), default=0)
    h = ["Full Name", "Prefix", "First Name", "Middle Name", "Last Name", "Suffix",
         "Nickname", "Organization", "Department", "Title", "Role"]
    for i in range(1, mx("emails") + 1):
        h += [f"Email {i}", f"Email {i} Label"]
    for i in range(1, mx("phones") + 1):
        h += [f"Phone {i}", f"Phone {i} Label"]
    for i in range(1, mx("addrs") + 1):
        h += [f"Address {i} {s}" for s in ("Label", "Street", "Extended", "PO Box", "City",
                                            "Region", "Postal Code", "Country")]
    for i in range(1, mx("urls") + 1):
        h += [f"Website {i}", f"Website {i} Label"]
    h += ["Birthday", "Anniversary", "Other Dates", "Categories", "Note"]
    if opts.include_extras:
        h += sorted({f.name for c in contacts for f in c.extras})
    h.append("Merged Records")
    if opts.dup_column:
        h.append("Duplicate Group")
    if opts.drop_empty_columns:
        h = [col for col in h if col == "Full Name" or any(r.get(col) for r in rows)]
    with open(out_path, "w", newline="", encoding="utf-8-sig" if opts.excel_bom else "utf-8") as f:
        w = csv.DictWriter(f, fieldnames=h, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    return len(h)


# =====================================================================
# vCard 3.0 output
# =====================================================================

def esc(s):
    return (s.replace("\\", "\\\\").replace("\r\n", "\n").replace("\r", "\n")
             .replace("\n", "\\n").replace(",", "\\,").replace(";", "\\;"))


def esc_raw(s):
    return s.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\\n")


def fold(line):
    """Fold to 75 octets per line without splitting UTF-8 characters."""
    b = line.encode("utf-8")
    if len(b) <= 75:
        return line
    if len(b) == len(line):                                   # pure ASCII: fast path
        chunks = [line[:75]] + [line[i:i + 74] for i in range(75, len(line), 74)]
        return "\r\n ".join(chunks)
    chunks, cur, size, limit = [], [], 0, 75
    for ch in line:
        n = len(ch.encode("utf-8"))
        if size + n > limit:
            chunks.append("".join(cur))
            cur, size, limit = [], 0, 74
        cur.append(ch)
        size += n
    chunks.append("".join(cur))
    return "\r\n ".join(chunks)


def fmt_params(params, drop=("ENCODING", "CHARSET")):
    out = []
    for k, vals in params.items():
        if k in drop or not vals:
            continue
        vs = [f'"{v}"' if re.search(r'[:;,]', v) else v for v in vals]
        out.append(f";{k}={','.join(vs)}")
    return "".join(out)


def _type_param(types, pref, extra=()):
    ts = []
    for t in list(extra) + list(types):
        t = t.upper()
        if t not in ts:
            ts.append(t)
    if pref:
        ts.append("PREF")
    return ";TYPE=" + ",".join(ts) if ts else ""


def contact_to_vcard(c, opts):
    L = ["BEGIN:VCARD", "VERSION:3.0", "PRODID:-//vcard_tool//EN"]
    L.append("N:" + ";".join(esc(x) for x in c.n))
    L.append("FN:" + esc(c.display_name()))
    if c.nicknames:
        L.append("NICKNAME:" + ",".join(esc(x) for x in c.nicknames))
    if c.org:
        L.append("ORG:" + ";".join(esc(x) for x in c.org))
    if c.title:
        L.append("TITLE:" + esc(c.title))
    if c.role:
        L.append("ROLE:" + esc(c.role))

    item = 0

    def emit(name, f, value, extra=(), pref_ok=False, params=None):
        nonlocal item
        prefix = ""
        if f.label:
            item += 1
            prefix = f"item{item}."
        p = params if params is not None else _type_param(f.types, f.pref and pref_ok, extra)
        L.append(f"{prefix}{name}{p}:{value}")
        if f.label:
            L.append(f"{prefix}X-ABLabel:{esc(f.label)}")

    for attr, name, extra in (("emails", "EMAIL", ("internet",)), ("phones", "TEL", ()),
                              ("addrs", "ADR", ()), ("urls", "URL", ())):
        pref_used = False
        for f in getattr(c, attr):
            if name == "ADR":
                value = ";".join(esc(x) for x in f.value)
            elif name == "URL":
                value = esc_raw(f.value)
            else:
                value = esc(f.value)
            emit(name, f, value, extra, pref_ok=not pref_used)
            pref_used = pref_used or f.pref

    for f in [c.bday, c.anniv] + c.dates:
        if f is not None:
            emit(f.name, f, f.raw, params=fmt_params(f.params))
    if c.categories:
        L.append("CATEGORIES:" + ",".join(esc(x) for x in c.categories))
    note = c.note_text(opts)
    if note:
        L.append("NOTE:" + esc(note))
    for f in c.extras:
        emit(f.name, f, f.raw, params=fmt_params(f.params))
    if not c.person_name() and c.org:
        L.append("X-ABShowAs:COMPANY")
    if c.uid:
        L.append("UID:" + esc(c.uid))
    if opts.keep_photos and c.photo is not None:
        p = c.photo
        enc = (p.params.get("ENCODING") or [""])[0].upper()
        if enc in ("B", "BASE64"):
            t = (p.params.get("TYPE") or ["jpeg"])[0].upper()
            L.append(f"PHOTO;ENCODING=b;TYPE={t}:" + re.sub(r"\s+", "", p.value))
        else:
            L.append("PHOTO" + fmt_params(p.params) + ":" + p.value.strip())
    L.append("END:VCARD")
    return "\r\n".join(fold(x) for x in L) + "\r\n"


def write_vcf(contacts, out_path, opts):
    with open(out_path, "w", encoding="utf-8", newline="") as f:
        for c in contacts:
            f.write(contact_to_vcard(c, opts))


# =====================================================================
# Top-level operations
# =====================================================================

_CARD_RE = re.compile(r"^BEGIN:VCARD[ \t]*\r?$.*?^END:VCARD[ \t]*\r?$", re.I | re.M | re.S)


def vobject_check(path, expected=None, what="file", limit=20):
    """Independent second opinion: parse each card with the vobject library.
    Returns report lines. Skips gracefully if vobject isn't installed."""
    head = f"INDEPENDENT CHECK (vobject) of {what}"
    try:
        import vobject
    except ImportError:
        return [head, "  Skipped - vobject is not installed for this Python. To enable:",
                f"  {sys.executable} -m pip install vobject"]
    text, _ = read_vcf_text(path)
    chunks = _CARD_RE.findall(text)
    ok, no_fn, failures = 0, 0, []
    for n, chunk in enumerate(chunks, 1):
        try:
            card = vobject.readOne(chunk)
            ok += 1
            if "fn" not in card.contents:
                no_fn += 1
        except Exception as e:                       # vobject raises several types
            m = re.search(r"^FN[;:][^\r\n]*", chunk, re.M | re.I)
            who = m.group(0).split(":", 1)[-1] if m else f"card #{n}"
            failures.append(f"{_short(who, 35)}: {_short(type(e).__name__ + ' - ' + str(e), 70)}")
    version = getattr(vobject, "VERSION", "")
    out = [head + (f" - vobject {version}" if version else ""),
           f"  Cards read OK: {ok} of {len(chunks)}"]
    if expected is not None:
        out.append(f"  Contacts written: {expected} - " +
                   ("MATCH" if expected == ok == len(chunks) else "MISMATCH - investigate"))
    if no_fn:
        out.append(f"  Cards without FN (display name): {no_fn}")
    for f in failures[:limit]:
        out.append(f"  FAILED  {f}")
    if len(failures) > limit:
        out.append(f"  … {len(failures) - limit} more failures")
    if not failures and expected is None:
        out.append("  No parse failures.")
    return out


def _merge_section(res, limit=40):
    out = []
    if res.merges:
        out.append(f"MERGED: {len(res.merges)} contacts built from "
                   f"{sum(len(names) for _, names, _ in res.merges)} records")
        for n, (m, names, why) in enumerate(res.merges[:limit], 1):
            out.append(f"  M{n} {_short(m.display_name(), 40)}  <- {len(names)} records "
                       f"({', '.join(why)})")
            if len({x.casefold() for x in names}) > 1:
                out.append(f"       names: {_short(' | '.join(dict.fromkeys(names)), 100)}")
            for a in m.alt:
                out.append(f"       kept alternate - {_short(a, 90)}")
        if len(res.merges) > limit:
            out.append(f"  … {len(res.merges) - limit} more")
    elif res.groups_unmerged:
        out.append(f"DUPLICATE GROUPS FOUND (merging is off): {res.groups_unmerged}"
                   " - enable merging or the Duplicate Group column")
    else:
        out.append("MERGED: none (no duplicates found)")
    if res.review:
        out += ["", f"NEEDS REVIEW - not merged automatically: {len(res.review)}",
                "  Shared email/phone but different names, or the same one-word name.",
                "  Could be a nickname, spouse, or shared office line - check by hand."]
        for n, (a, b, why) in enumerate(res.review[:limit], 1):
            out.append(f"  R{n} {_short(a, 35)}  /  {_short(b, 35)}  ({why})")
        if len(res.review) > limit:
            out.append(f"  … {len(res.review) - limit} more (enable the Duplicate Group column in CSV)")
    return out


def convert(path, out_path, opts=None, fmt=None):
    opts = opts or Options()
    fmt = fmt or ("vcf" if out_path.lower().endswith((".vcf", ".vcard")) else "csv")
    res = process(path, opts)
    lines = [f"Source:   {path}", f"Wrote:    {out_path}  ({'vCard 3.0' if fmt == 'vcf' else 'CSV'})", "",
             f"vCards read:       {res.records}",
             f"Contacts written:  {len(res.contacts)}"]
    if fmt == "vcf":
        write_vcf(res.contacts, out_path, opts)
        photos = sum(1 for c in res.contacts if c.photo is not None)
        lines.append(f"Photos:            {photos if opts.keep_photos else 0}"
                     + ("" if opts.keep_photos else f" (dropped {photos})"))
    else:
        cols = write_csv(res.contacts, out_path, opts)
        lines.append(f"Columns:           {cols}")
    lines += ["", "CLEANUP"]
    lines += [f"  {k}: {v}" for k, v in sorted(res.stats.items())] or ["  (nothing to clean)"]
    for k, v in res.warnings.items():
        lines.append(f"  WARNING - {k}: {v}")
    lines += [""] + _merge_section(res)
    if fmt == "vcf" and opts.verify_vobject:
        lines += [""] + vobject_check(out_path, expected=len(res.contacts), what="exported file")
    return "\n".join(lines)


def analyze(path, opts=None):
    opts = opts or Options()
    records, enc, warnings = parse_vcf(path)
    versions, rec_with, total, maxper = Counter(), Counter(), Counter(), Counter()
    types, example, ablabels = defaultdict(Counter), {}, Counter()
    bin_n = bin_bytes = 0
    notes = notes_bs = notes_dbl = 0
    runaway = Counter()
    for rec in records:
        per = Counter()
        for p in rec.props:
            per[p.name] += 1
            if p.name == "VERSION":
                versions[p.value.strip()] += 1
            for t in p.params.get("TYPE", []):
                types[p.name][t] += 1
            if p.name == "X-ABLABEL":
                ablabels[apple_label(deep_unescape(p.value))] += 1
            if p.binary:
                bin_n += 1
                bin_bytes += len(p.value) * 3 // 4
            if p.name not in example and p.value.strip():
                example[p.name] = "<binary>" if p.binary else _short(deep_unescape(p.value))
            if not p.binary and _RUNAWAY_RE.search(p.value):
                runaway[p.name] += 1
            if p.name == "NOTE":
                notes += 1
                notes_bs += "\\" in p.value
                notes_dbl += bool(_RESIDUAL_ESC_RE.search(unescape(p.value)))
        for k, c in per.items():
            rec_with[k] += 1
            total[k] += c
            maxper[k] = max(maxper[k], c)

    res = process(path, opts)

    def dest(name):
        if name in ("PHOTO", "UID"):
            return "vCard"
        if name in BINARY_PROPS or name in NOISE_PROPS:
            return "dropped"
        return "both" if name in HANDLED else "extra"

    out = [f"File:      {path}",
           f"Size:      {os.path.getsize(path):,} bytes   Encoding: {enc}",
           f"vCards:    {len(records)}   Versions: " +
           (", ".join(f"{v} ({c})" for v, c in versions.most_common()) or "not stated"),
           "", "FIELDS FOUND",
           "  Export: both = CSV column(s) and vCard; vCard = vCard output only;",
           "          extra = vCard, and CSV only with 'Include other fields'; dropped = never", ""]
    w = max([len(k) for k in rec_with] + [8])
    out.append(f"  {'Field':<{w}}  {'Contacts':>8} {'Total':>6} {'Max':>4}  {'Export':<7}  Description / example")
    out.append("  " + "-" * (w + 60))
    for k, c in sorted(rec_with.items(), key=lambda kv: (-kv[1], kv[0])):
        desc = KNOWN_PROPS.get(k, "")
        ex = example.get(k, "")
        info = f"{desc}: {ex}" if desc and ex else (desc or ex)
        out.append(f"  {k:<{w}}  {c:>8} {total[k]:>6} {maxper[k]:>4}  {dest(k):<7}  {_short(info, 60)}")

    tv = [(k, cnt) for k, cnt in types.items() if cnt]
    if tv:
        out += ["", "TYPE VALUES (labels attached to fields)"]
        for k, cnt in sorted(tv):
            out.append(f"  {k}: " + ", ".join(f"{t} ({n})" for t, n in cnt.most_common()))
    if ablabels:
        out += ["", "CUSTOM LABELS (X-ABLabel)",
                "  " + ", ".join(f"{t or '<empty>'} ({n})" for t, n in ablabels.most_common())]

    out += ["", "JUNK / CLEANUP (with current options)",
            f"  NOTE fields total: {notes}",
            f"  NOTE fields containing backslashes: {notes_bs}",
            f"  NOTE fields double-escaped: {notes_dbl}",
            f"  Embedded photos/media: {bin_n} (~{bin_bytes / 1024:,.0f} KB)",
            "  Runaway backslashes (Outlook re-escaping) by field: " +
            (", ".join(f"{k} {v}" for k, v in runaway.most_common()) or "none")]
    out += [f"  {k}: {v}" for k, v in sorted(res.stats.items())]
    for k, v in res.warnings.items():
        out.append(f"  WARNING - {k}: {v}")
    out.append(f"  Contacts with a legitimate note after cleanup: "
               f"{sum(1 for c in res.contacts if c.notes)}")

    out += [""] + _merge_section(res, limit=100)
    mx = lambda attr: max((len(getattr(c, attr)) for c in res.contacts), default=0)
    out += ["", "OUTPUT PREVIEW", f"  Contacts to export: {len(res.contacts)} (from {len(records)} vCards)",
            f"  Max per contact - emails {mx('emails')}, phones {mx('phones')}, "
            f"addresses {mx('addrs')}, websites {mx('urls')}"]
    if opts.verify_vobject:
        out += ["", *vobject_check(path, what="source file"),
                "  (Failures here mean the ORIGINAL file has cards a standard parser rejects;",
                "   this tool reads them anyway. The exported file is what must pass.)"]
    return "\n".join(out)


# =====================================================================
# GUI
# =====================================================================

OPTION_LABELS = [
    ("clean_notes", "Clean notes (unescape, strip Outlook boilerplate)"),
    ("drop_outlook_junk", "Drop ms-outlook:// links and their labels"),
    ("merge_duplicates", "Merge duplicate contacts (combine all their info)"),
    ("merge_name_only", "…also merge when only the full name matches"),
    ("conflicts_to_note", "Keep conflicting merged values in the note"),
    ("tag_departed", "Tag people who left with category 'Former Employee'"),
    ("dedupe_values", "Merge repeated emails/phones/addresses in a contact"),
    ("normalize_phones", "Normalize US phone numbers to +1XXXXXXXXXX"),
    ("skip_empty_records", "Skip contacts with no usable data"),
    ("keep_photos", "vCard: keep contact photos"),
    ("include_extras", "CSV: include other fields (IM, social, X-…)"),
    ("drop_empty_columns", "CSV: drop columns that are empty for every contact"),
    ("dup_column", "CSV: add 'Duplicate Group' column (unmerged / review)"),
    ("excel_bom", "CSV: Excel-friendly encoding (UTF-8 with BOM)"),
    ("verify_vobject", "Verify with vobject (exported vCard; source on Analyze)"),
]


SETTINGS_NAME = "vcard_tool_settings.json"


def _settings_paths():
    """Next to the script first; home folder as a fallback if that isn't writable."""
    here = os.path.dirname(os.path.abspath(__file__))
    return [os.path.join(here, SETTINGS_NAME),
            os.path.join(os.path.expanduser("~"), "." + SETTINGS_NAME)]


def load_settings():
    for path in _settings_paths():
        if os.path.isfile(path):
            try:
                with open(path, encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    return data, path
            except (OSError, ValueError):
                pass                      # unreadable/corrupt: ignore, defaults apply
    return {}, None


def save_settings(data):
    for path in _settings_paths():
        tmp = path + ".tmp"
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
            os.replace(tmp, path)         # atomic: never leaves a half-written file
            return path
        except OSError:
            try:
                os.remove(tmp)
            except OSError:
                pass
    return None


def reveal(path):
    try:
        if sys.platform == "darwin":
            subprocess.run(["open", "-R", path], check=False)
        elif sys.platform.startswith("win"):
            subprocess.run(["explorer", "/select,", os.path.normpath(path)], check=False)
        else:
            subprocess.run(["xdg-open", os.path.dirname(path) or "."], check=False)
    except OSError:
        pass


def run_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk
        from tkinter.scrolledtext import ScrolledText
        import tkinter.font as tkfont
    except ImportError:
        print("Tkinter is not available in this Python. Use the command line instead:\n")
        print("  python3 vcard_tool.py analyze contacts.vcf")
        print("  python3 vcard_tool.py convert contacts.vcf -o contacts.csv")
        print("  python3 vcard_tool.py convert contacts.vcf -o cleaned.vcf\n")
        print("On macOS with Homebrew Python: brew install python-tk")
        return 1

    root = tk.Tk()
    root.title("vCard Analyzer, Merger & Converter")
    root.geometry("1040x740")
    root.minsize(800, 520)

    settings, settings_path = load_settings()
    saved_opts = settings.get("options") if isinstance(settings.get("options"), dict) else {}
    saved_dir = settings.get("last_dir")
    path_var = tk.StringVar()
    status_var = tk.StringVar(value="Choose a .vcf file to begin." + (
        f"  (Settings loaded from {settings_path})" if settings_path else ""))
    defaults = Options()
    opt_vars = {}
    for k, _ in OPTION_LABELS:
        v = saved_opts.get(k)
        opt_vars[k] = tk.BooleanVar(value=v if isinstance(v, bool) else getattr(defaults, k))
    start_dir = saved_dir if isinstance(saved_dir, str) and os.path.isdir(saved_dir) \
        else os.path.expanduser("~")
    state = {"last_dir": start_dir, "last_out": None, "busy": False}

    def persist():
        save_settings({"last_dir": state["last_dir"],
                       "options": {k: v.get() for k, v in opt_vars.items()}})

    def quit_app():
        persist()
        root.destroy()

    def reset_defaults():
        for k, var in opt_vars.items():
            var.set(getattr(defaults, k))
        status_var.set("Options reset to defaults.")

    root.protocol("WM_DELETE_WINDOW", quit_app)       # window close button
    if sys.platform == "darwin":
        try:
            root.createcommand("::tk::mac::Quit", quit_app)   # Cmd-Q / app menu Quit
        except tk.TclError:
            pass
    results = queue.Queue()

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(1, weight=1)
    frm.rowconfigure(3, weight=1)

    ttk.Label(frm, text="vCard file:").grid(row=0, column=0, sticky="w")
    ttk.Entry(frm, textvariable=path_var).grid(row=0, column=1, sticky="ew", padx=6)

    def browse():
        p = filedialog.askopenfilename(
            title="Select a vCard file", initialdir=state["last_dir"],
            filetypes=[("vCard files", "*.vcf *.vcard"), ("All files", "*.*")])
        if p:
            path_var.set(p)
            state["last_dir"] = os.path.dirname(p)
            persist()
            status_var.set("Ready. Analyze first to see what's in the file and what will merge.")

    ttk.Button(frm, text="Browse…", command=browse).grid(row=0, column=2)

    box = ttk.LabelFrame(frm, text="Options", padding=8)
    box.grid(row=1, column=0, columnspan=3, sticky="ew", pady=8)
    for i, (k, text) in enumerate(OPTION_LABELS):
        ttk.Checkbutton(box, text=text, variable=opt_vars[k]).grid(
            row=i // 2, column=i % 2, sticky="w", padx=(0, 24), pady=1)

    bar = ttk.Frame(frm)
    bar.grid(row=2, column=0, columnspan=3, sticky="ew")
    out = ScrolledText(frm, wrap="none", height=20)
    out.configure(font=tkfont.nametofont("TkFixedFont"))
    out.grid(row=3, column=0, columnspan=3, sticky="nsew", pady=(8, 4))
    status = ttk.Frame(frm)
    status.grid(row=4, column=0, columnspan=3, sticky="ew")
    ttk.Label(status, textvariable=status_var).pack(side="left")
    prog = ttk.Progressbar(status, mode="indeterminate", length=140)   # shown only while busy

    def current_opts():
        return Options(**{k: v.get() for k, v in opt_vars.items()})

    def show(text):
        out.delete("1.0", "end")
        out.insert("1.0", text)

    def need_file():
        p = path_var.get().strip()
        if not p or not os.path.isfile(p):
            messagebox.showwarning("No file", "Choose a valid .vcf file first.")
            return None
        return p

    buttons = []

    def run_async(label, fn, *args, on_ok=None):
        if state["busy"]:
            return
        state["busy"] = True
        for b in buttons:
            b.state(["disabled"])
        status_var.set(label + "…")
        prog.pack(side="right")
        prog.start(12)

        def worker():
            try:
                results.put(("ok", fn(*args), on_ok))
            except Exception:
                results.put(("err", traceback.format_exc(), None))

        threading.Thread(target=worker, daemon=True).start()

    def poll():
        try:
            kind, payload, on_ok = results.get_nowait()
        except queue.Empty:
            root.after(100, poll)
            return
        prog.stop()
        prog.pack_forget()
        state["busy"] = False
        for b in buttons:
            b.state(["!disabled"])
        if not state["last_out"]:
            reveal_btn.state(["disabled"])
        show(payload)
        if kind == "ok":
            status_var.set("Done.")
            if on_ok:
                on_ok()
        else:
            status_var.set("Failed - see details above.")
        root.after(100, poll)

    def do_analyze():
        p = need_file()
        if p:
            run_async("Analyzing", analyze, p, current_opts())

    def do_export(fmt):
        p = need_file()
        if not p:
            return
        stem = os.path.splitext(os.path.basename(p))[0]
        if fmt == "csv":
            dest = filedialog.asksaveasfilename(
                title="Save CSV as", initialdir=os.path.dirname(p), initialfile=stem + ".csv",
                defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        else:
            dest = filedialog.asksaveasfilename(
                title="Save cleaned vCard as", initialdir=os.path.dirname(p),
                initialfile=stem + "_cleaned.vcf", defaultextension=".vcf",
                filetypes=[("vCard", "*.vcf")])
        if not dest:
            return
        if os.path.abspath(dest) == os.path.abspath(p):
            messagebox.showerror("Same file", "Choose a different file name - "
                                 "the original is never overwritten.")
            return

        def ok():
            state["last_out"] = dest
            reveal_btn.state(["!disabled"])
            status_var.set(f"Saved {os.path.basename(dest)}")

        run_async("Converting" if fmt == "csv" else "Exporting", convert, p, dest,
                  current_opts(), fmt, on_ok=ok)

    def save_output():
        text = out.get("1.0", "end").strip()
        if not text:
            return
        dest = filedialog.asksaveasfilename(
            title="Save report", initialdir=state["last_dir"], initialfile="vcard_report.txt",
            defaultextension=".txt", filetypes=[("Text", "*.txt")])
        if dest:
            with open(dest, "w", encoding="utf-8") as f:
                f.write(text + "\n")
            status_var.set(f"Report saved to {os.path.basename(dest)}")

    for text, cmd in (("Analyze", do_analyze),
                      ("Convert to CSV…", lambda: do_export("csv")),
                      ("Export clean vCard…", lambda: do_export("vcf")),
                      ("Save report…", save_output)):
        b = ttk.Button(bar, text=text, command=cmd)
        b.pack(side="left", padx=(0, 6))
        buttons.append(b)
    reveal_btn = ttk.Button(bar, text="Show output in folder",
                            command=lambda: state["last_out"] and reveal(state["last_out"]))
    reveal_btn.pack(side="left")
    reveal_btn.state(["disabled"])
    ttk.Button(bar, text="Quit", command=quit_app).pack(side="right")
    ttk.Button(bar, text="Reset options", command=reset_defaults).pack(side="right", padx=(0, 6))

    root.after(100, poll)
    root.mainloop()
    return 0


# =====================================================================
# CLI
# =====================================================================

def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if not argv or argv[0] == "gui":
        return run_gui()
    ap = argparse.ArgumentParser(description="Analyze vCard files, merge duplicates, and export "
                                             "clean CSV or vCard. Run with no arguments for the GUI.")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("analyze", help="Report fields, junk, and what would be merged")
    a.add_argument("file")
    a.add_argument("--report", help="Also write the report to this text file")
    a.add_argument("--no-merge", action="store_true")
    a.add_argument("--no-name-merge", action="store_true")
    a.add_argument("--no-verify", action="store_true", help="Skip the vobject check of the source")
    c = sub.add_parser("convert", help="Export to CSV or cleaned vCard")
    c.add_argument("file")
    c.add_argument("-o", "--output", help="Output path; .vcf/.vcard = vCard, else CSV "
                                          "(default: <name>.csv next to the input)")
    c.add_argument("--format", choices=["csv", "vcf"], help="Override the output format")
    c.add_argument("--report", help="Also write the conversion summary to this text file")
    c.add_argument("--raw-notes", action="store_true", help="Don't clean NOTE fields")
    c.add_argument("--keep-outlook-links", action="store_true", help="Keep ms-outlook:// links")
    c.add_argument("--no-dedupe", action="store_true", help="Keep repeated values within a contact")
    c.add_argument("--no-merge", action="store_true", help="Don't merge duplicate contacts")
    c.add_argument("--no-name-merge", action="store_true",
                   help="Merge only on shared email/phone, not on matching name alone")
    c.add_argument("--no-conflict-note", action="store_true",
                   help="Don't append conflicting merged values to the note")
    c.add_argument("--normalize-phones", action="store_true", help="US numbers to +1XXXXXXXXXX")
    c.add_argument("--no-photos", action="store_true", help="vCard: drop photos")
    c.add_argument("--no-departed-tag", action="store_true",
                   help=f"Don't add the '{DEPARTED_CATEGORY}' category")
    c.add_argument("--include-extras", action="store_true", help="CSV: export unmapped fields")
    c.add_argument("--keep-empty-columns", action="store_true")
    c.add_argument("--keep-empty-records", action="store_true")
    c.add_argument("--dup-column", action="store_true", help="CSV: add 'Duplicate Group' column")
    c.add_argument("--no-bom", action="store_true", help="CSV: plain UTF-8 (no Excel BOM)")
    c.add_argument("--no-verify", action="store_true", help="vCard: skip the vobject check of the output")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.file):
        ap.error(f"file not found: {args.file}")
    if args.cmd == "analyze":
        report = analyze(args.file, Options(merge_duplicates=not args.no_merge,
                                            merge_name_only=not args.no_name_merge,
                                            verify_vobject=not args.no_verify))
        print(report)
        if args.report:
            with open(args.report, "w", encoding="utf-8") as f:
                f.write(report + "\n")
        return 0
    opts = Options(
        clean_notes=not args.raw_notes, drop_outlook_junk=not args.keep_outlook_links,
        dedupe_values=not args.no_dedupe, merge_duplicates=not args.no_merge,
        merge_name_only=not args.no_name_merge, conflicts_to_note=not args.no_conflict_note,
        normalize_phones=args.normalize_phones, keep_photos=not args.no_photos,
        tag_departed=not args.no_departed_tag,
        include_extras=args.include_extras, drop_empty_columns=not args.keep_empty_columns,
        skip_empty_records=not args.keep_empty_records, dup_column=args.dup_column,
        excel_bom=not args.no_bom, verify_vobject=not args.no_verify)
    fmt = args.format
    out = args.output or os.path.splitext(args.file)[0] + (".vcf" if fmt == "vcf" else ".csv")
    if os.path.abspath(out) == os.path.abspath(args.file):
        ap.error("output would overwrite the input file; choose a different name")
    summary = convert(args.file, out, opts, fmt)
    print(summary)
    if args.report:
        with open(args.report, "w", encoding="utf-8") as f:
            f.write(summary + "\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
