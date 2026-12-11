"""
D&O quote / binder letter parser -> Summary of Underlying Coverages schedule.

One PDF per layer (primary, excess, quota share participants). Rebuilds text lines from
word positions, pulls insurer, limit, part-of, attachment, premium, policy numbers,
retention, period, insured and coverage, assembles the tower (QS blocks, followed policy,
inferred primary when no primary letter is supplied) and writes input cells only.
"""
import re
import os
from dataclasses import dataclass, field
from typing import Optional
from collections import Counter

import pdfplumber
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------
FIX_TEMPLATE_FORMULAS = True   # patch AK premium-total SUMIF, W4:AE4 circular counters, AL blank-row #DIV/0!
ADD_REVIEW_SHEET = True
REVIEW_SHEET = "Parser review"
MAX_PAGES = 6        # key terms sit in the first pages; later pages are forms
COL_GAP = 12         # word gap (pt) that starts a new column when rebuilding lines
LINE_TOL = 3         # words within this many pt vertically share a line

COVERAGE_COLS = ["D&O Side A Only", "D&O A&B", "D&O A,B,C", "E&O", "EPL",
                 "Fiduciary", "Crime", "Cyber", "Other"]

MONEY_TOKEN = re.compile(r"^\(?\$\d[\d,]*(?:\.\d+)?(?:mm|m|k)?\)?[*,;.:]*$", re.I)
MONEY_ANY = re.compile(r"\(?\$\d[\d,]*(?:\.\d+)?(?:\s?(?:mm|million|m|thousand|k)\b)?\)?", re.I)
AMT = r"(\(?\$\d[\d,]*(?:\.\d+)?(?:\s?(?:mm|m|k)\b)?\)?)"

NAME_TAIL = (r"(?:,? (?:Company|Corporation|Corp\.?|Co\.?|Ltd\.?|Limited|Plc|PLC|SE|S\.A\.|AG|N\.V\.|"
             r"Inc\.?|of|America|Pittsburgh,?|PA\.?|Pa\.?|&|and|Liability|Insurance|Specialty|Surety|Fire|"
             r"Exchange|Association|Indemnity|US|U\.S\.|Global|Risks|Mutual|Bermuda|Europe|UK))*")
INSURER_NAME = re.compile(
    r"([A-Z][\w&'’.\-]*(?: (?:and (?=(?:Surplus|Marine|Casualty|Accident|Fire|Guaranty|Indemnity|Specialty|Health|Life)\b))?[A-Z&][\w&'’.,\-]*){0,6}? "
    r"(?:Insurance|Indemnity|Assurance|Casualty|Specialty|Syndicates?|Underwriters|Reinsurance)" + NAME_TAIL + r")")
LLOYDS_NAME = re.compile(r"((?:Underwriters at )?Lloyd['’]?s(?:[^$\n(]*?))(?=\s{3,}|\s+\$|\s+TBD|\s*\(|\s+Primary|\s*$)", re.I)
COMPANY_WORD = re.compile(r"insurance|indemnity|assurance|casualty|syndicate|underwriters|lloyd|reinsurance|surety", re.I)

DATE_RE = re.compile(r"(\d{1,2}/\d{1,2}/\d{2,4}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{4}"
                     r"|\d{1,2}-(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*-\d{2,4})", re.I)

UL_HEAD = re.compile(r"schedule of underlying|underlying (?:insurance|polic|program|coverage|excess|carrier)|"
                     r"other underlying|^\s*underlying\s*:?\s*$|lead a side|quota share maximum|"
                     r"^\s*followed (?:form|policy)\b|^\s*primary polic(?:y|ies)\s*(?:\(followed\))?\s*:?\s*$", re.I)
UL_ROW = re.compile(r"^\s*(?:primary|followed policy|\d+(?:st|nd|rd|th)\s+excess|excess\s{2,}|underlying|layer)\b", re.I)
OWN_RESET = re.compile(r"^\s*(?:\d+\.\s*)?(?:(?:total|policy|annual|gross|qbe)\s+)?premium\b|^\s*(?:limits? of liability|"
                       r"limit of insurance|aggregate limit|attachment point|policy period|commission|endorsements?|forms?\b|"
                       r"policy forms?|subjectivities|conditions|terms and conditions|type of business|pending|discovery|"
                       r"extended reporting|quote option|option \d|premium quoted|the following|layer details|covering)", re.I)


def money(s) -> Optional[float]:
    if s is None:
        return None
    t = str(s).lower().replace("usd", "").replace("(", "").replace(")", "").replace("$", "")
    t = t.replace(",", "").replace("*", "").strip().rstrip(".;:")
    m = re.match(r"(\d+(?:\.\d+)?)\s*(mm|million|m|thousand|k)?", t)
    if not m:
        return None
    v = float(m.group(1))
    u = m.group(2) or ""
    if u in ("m", "mm", "million"):
        v *= 1_000_000
    elif u in ("k", "thousand"):
        v *= 1_000
    return v


def is_money(w) -> bool:
    return bool(MONEY_TOKEN.match(w["text"]))


def norm_name(s: str) -> str:
    s = re.sub(r"\((?:admitted|non-admitted|surplus lines|e&s)\)", "", s or "", flags=re.I)
    s = re.sub(r"\s+", " ", s).strip(" ,;:")
    return s


def clean_insurer(s: str) -> str:
    s = re.split(r"\s{3,}|\s+\(|,\s+an?\s|\s+an?\s+admitted|\s+[\"“]|\s+rated\b|\s+non-admitted|"
                 r"\s+admitted\b|\s+-\s|\s+is\s+(?:a|an|the|pleased|rated)\b|\s+agrees\b", s or "", flags=re.I)[0]
    s = s.strip(" ,;:")
    s = re.sub(r"\s+(?:of|and|&)$", "", s)
    letters = [c for c in s if c.isalpha()]
    if letters and sum(c.isupper() for c in letters) / len(letters) > 0.6:
        out = []
        for i, w in enumerate(s.split()):
            core = w.strip(".,")
            if not core.isupper():
                out.append(w)
            elif core.lower() in ("of", "and", "the") and i > 0:
                out.append(w.lower())
            elif len(core) <= 3 and core.lower() not in ("co", "inc", "ltd", "plc", "of"):
                out.append(w)
            else:
                out.append(w[:1] + w[1:].lower())
        s = " ".join(out)
    return s


def smart_case(s: str) -> str:
    """Title-case ALL-CAPS words (same length) so the insurer-name pattern can match them."""
    return re.sub(r"\b[A-Z][A-Z'\u2019]+\b", lambda m: m.group(0)[:1] + m.group(0)[1:].lower(), s or "")


def name_in(text):
    """First insurer / Lloyd's name in text, returned from the original (unchanged case) text."""
    sc = smart_case(text)
    ms = [m for m in (INSURER_NAME.search(sc), LLOYDS_NAME.search(sc)) if m]
    if not ms:
        return None, None
    m = min(ms, key=lambda m: m.start(1))
    return text[m.start(1):m.end(1)], m.start(1)


def carrier_key(name: str) -> str:
    n = (name or "").lower()
    if "lloyd" in n or "beazley" in n or "syndicate" in n:
        return "lloyds"
    generic = {"the", "national", "american", "first", "general", "great", "united"}
    words = re.findall(r"[a-z&']+", n)
    if not words:
        return ""
    if words[0] in generic and len(words) > 1:
        return words[0] + " " + words[1]
    return words[0]


def insured_key(s: str) -> str:
    s = re.sub(r"\b(corporation|corp|incorporated|inc|llc|ltd|limited|company|co|the)\b\.?", "", (s or "").lower())
    return re.sub(r"[^a-z0-9]", "", s)


def iso_date(d: str) -> str:
    try:
        from dateutil import parser as dp
        return dp.parse(d, fuzzy=True).strftime("%Y-%m-%d")
    except Exception:
        return d.strip()


# ---------------------------------------------------------------------------
# Document: words -> lines with geometry
# ---------------------------------------------------------------------------
class Doc:
    def __init__(self, words):
        self.lines = organize(words)
        self.text = "\n".join(l["text"] for l in self.lines)
        self._mark_zones()

    def _mark_zones(self):
        zone, sticky = False, 0
        for i, ln in enumerate(self.lines):
            t = ln["text"]
            if UL_HEAD.search(t):
                zone = True
                sticky = 4 if re.match(r"^\s*followed (?:form|policy)\b", t, re.I) else 0
            elif OWN_RESET.search(t) and sticky == 0:
                zone = False
            elif sticky > 0:
                sticky -= 1
            ln["ul"] = zone
            ln["ulrow"] = bool(UL_ROW.match(t))


def clean_word(s):
    return re.sub(r"\s+", " ", (s or "").replace(" ", " ")).strip()


def read_words(path, max_pages=MAX_PAGES):
    out = []
    with pdfplumber.open(path) as pdf:
        for pi, pg in enumerate(pdf.pages[:max_pages]):
            for w in pg.extract_words(keep_blank_chars=False, use_text_flow=False, x_tolerance=1.5):
                t = clean_word(w["text"])
                if t:
                    out.append(dict(text=t, x0=w["x0"], x1=w["x1"], top=w["top"], bottom=w["bottom"], page=pi + 1))
    return out


def organize(words):
    ws = sorted(words, key=lambda w: (w["page"], w["top"], w["x0"]))
    lines, cur = [], None
    for w in ws:
        if cur and w["page"] == cur["page"] and w["top"] - cur["top"] <= LINE_TOL:
            cur["words"].append(w)
        else:
            cur = dict(page=w["page"], top=w["top"], words=[w])
            lines.append(cur)
    for ln in lines:
        ln["words"].sort(key=lambda w: w["x0"])
        merged = []
        for w in ln["words"]:
            gap = w["x0"] - merged[-1]["x1"] if merged else None
            # glue pieces of one word split by the PDF; a clear overlap (bold / italic fonts with
            # wide glyph boxes) means a space char sat between them, so keep those apart
            if merged and -0.3 <= gap < 0.8:
                m = merged[-1]
                m["text"] += w["text"]
                m["x1"] = max(m["x1"], w["x1"])
                m["bottom"] = max(m["bottom"], w["bottom"])
                continue
            merged.append(dict(w))
        toks, i = [], 0
        while i < len(merged):
            w = merged[i]
            if (w["text"] in ("$", "USD", "US$") and i + 1 < len(merged)
                    and re.match(r"^\d[\d,]*(?:\.\d+)?\*?$", merged[i + 1]["text"])
                    and merged[i + 1]["x0"] - w["x1"] < 150):
                nw = dict(w)
                nw["text"] = "$" + merged[i + 1]["text"]
                nw["x1"] = merged[i + 1]["x1"]
                toks.append(nw)
                i += 2
                continue
            if w["text"].upper().startswith("USD") and re.match(r"^USD\d", w["text"], re.I):
                w = dict(w)
                w["text"] = "$" + w["text"][3:]
            toks.append(w)
            i += 1
        ln["words"] = toks
        ln["bottom"] = max(w["bottom"] for w in toks)
        parts, pos = [], 0
        for j, w in enumerate(toks):
            if j:
                sep = "   " if w["x0"] - toks[j - 1]["x1"] > COL_GAP else " "
                parts.append(sep)
                pos += len(sep)
            w["c0"] = pos
            parts.append(w["text"])
            pos += len(w["text"])
            w["c1"] = pos
        ln["text"] = "".join(parts)
    return lines


def doc_from_text(text):
    """Fallback when only plain text is available (no positions)."""
    d = Doc.__new__(Doc)
    d.lines = [dict(page=1, top=i * 12.0, bottom=i * 12.0 + 10, words=[], text=t) for i, t in enumerate(text.splitlines())]
    d.text = text
    d._mark_zones()
    return d


# ---------------------------------------------------------------------------
# Layer phrases: "$A part of $B excess of $C", wrapped cells followed by position
# ---------------------------------------------------------------------------
def _seq(words, k, options):
    """If words[k:] starts with one of the token sequences in options, return its length."""
    for opt in options:
        n = len(opt)
        if k + n <= len(words) and all(words[k + i]["text"].lower().rstrip(":.,") == opt[i] for i in range(n)):
            return n
    return 0


PART_OPTS = [("part", "of"), ("p/o",), ("po",), ("part-of",)]
XS_OPTS = [("excess", "of"), ("xs",), ("x/s",), ("in", "excess", "of")]


def _next_money(lines, li, k, ref_x0, ref_x1, hdr, max_gap=25):
    words = lines[li]["words"]
    if k + 1 < len(words) and is_money(words[k + 1]) and words[k + 1]["x0"] - words[k]["x1"] < max_gap \
            and _col_of(hdr, words[k + 1]) in (None, "limit"):
        return li, k + 1
    for li2 in (li + 1, li + 2):
        if li2 >= len(lines):
            break
        l2 = lines[li2]
        if l2["page"] != lines[li]["page"] or l2["top"] - lines[li]["top"] > 16 * (li2 - li):
            break
        if UL_ROW.match(l2["text"]) or other_insurer_on_line(l2["text"], "~"):
            break
        for k2, w in enumerate(l2["words"]):
            if is_money(w) and ref_x0 - 40 <= w["x0"] <= ref_x1 + 40:
                return li2, k2
    return None


def find_phrases(doc):
    lines = doc.lines
    out, used = [], set()
    for li, ln in enumerate(lines):
        words = ln["words"]
        for k, w in enumerate(words):
            if (li, k) in used or not is_money(w):
                continue
            ph = dict(line=li, limit=money(w["text"]), part_of=None, att=None, used={(li, k)}, last=(li, k))
            n = _seq(words, k + 1, PART_OPTS)
            cur_li, cur_k = li, k
            if n:
                nm = _next_money(lines, li, k + n, w["x0"], words[k + n]["x1"], header_classes(doc, li))
                if nm:
                    ph["part_of"] = money(lines[nm[0]]["words"][nm[1]]["text"])
                    ph["used"] |= {(li, k + i) for i in range(1, n + 1)} | {nm}
                    cur_li, cur_k = nm
                    if nm[0] == li:
                        ph["last"] = nm
                    else:
                        ph["last"] = (li, k + n)
            cw = lines[cur_li]["words"]
            n2 = _seq(cw, cur_k + 1, XS_OPTS)
            if n2:
                nm = _next_money(lines, cur_li, cur_k + n2, cw[cur_k]["x0"], cw[cur_k + n2]["x1"], [], max_gap=140)
                if nm:
                    ph["att"] = money(lines[nm[0]]["words"][nm[1]]["text"])
                    ph["used"] |= {(cur_li, cur_k + i) for i in range(1, n2 + 1)} | {nm}
                    if nm[0] == li:
                        ph["last"] = nm
            if ph["part_of"] is None and ph["att"] is None:
                continue
            used |= ph["used"]
            out.append(ph)
    return out


def _classify_header_word(t):
    t = t.lower()
    if "premium" in t:
        return "premium"
    if re.search(r"attach|excess|underlying|^xs$|^sir|retention", t):
        return "attachment"
    if "limit" in t:
        return "limit"
    return None


def header_classes(doc, li, max_up=300):
    """Column headers of the table that line li sits in: list of (center_x, class).
    Walks up past money rows to the nearest band of header words."""
    lines = doc.lines
    res, band_top = [], None
    for j in range(li - 1, max(-1, li - 30), -1):
        l = lines[j]
        if l["page"] != lines[li]["page"] or lines[li]["top"] - l["top"] > max_up:
            break
        if band_top is not None and band_top - l["top"] > 16:
            break
        if any(is_money(w) for w in l["words"]):
            if band_top is not None:
                break
            continue
        found = [((w["x0"] + w["x1"]) / 2, c) for w in l["words"] for c in [_classify_header_word(w["text"])] if c]
        if found:
            res += found
            if band_top is None:
                band_top = l["top"]
    return res


def _col_of(hdr, w):
    if not hdr or not any(c == "limit" for _, c in hdr):
        return None
    cx = (w["x0"] + w["x1"]) / 2
    return min(hdr, key=lambda h: abs(h[0] - cx))[1]


def other_insurer_on_line(text, own_key):
    text = smart_case(text)
    for m in INSURER_NAME.finditer(text):
        k = carrier_key(m.group(1))
        if k and k != own_key:
            return True
    if re.search(r"lloyd['’]?s", text, re.I) and own_key != "lloyds":
        return True
    return False


def own_phrase(doc, own_key):
    for ph in find_phrases(doc):
        ln = doc.lines[ph["line"]]
        if ln["ul"] or ln["ulrow"] or other_insurer_on_line(ln["text"], own_key):
            continue
        # same-line amounts after the phrase -> attachment / premium by header
        li, lk = ph["last"]
        extras = [w for k, w in enumerate(doc.lines[li]["words"]) if k > lk and is_money(w) and (li, k) not in ph["used"]]
        hdr = header_classes(doc, li)
        ph["premium"] = None
        for w in extras:
            v = money(w["text"])
            cx = (w["x0"] + w["x1"]) / 2
            cands = [(abs(x - cx), c) for x, c in hdr if c in ("premium", "attachment")]
            cls = min(cands)[1] if cands else None
            if cls is None:
                cls = "attachment" if ph["att"] is None and v >= 1_000_000 and v % 100_000 == 0 else "premium"
            if cls == "attachment" and ph["att"] is None:
                ph["att"] = v
            elif cls == "premium" and ph["premium"] is None:
                ph["premium"] = v
        return ph
    return None


# ---------------------------------------------------------------------------
# Geometric layer table (header row with limit / attachment / premium columns)
# ---------------------------------------------------------------------------
def own_layer_table(doc):
    lines = doc.lines
    for li, ln in enumerate(lines):
        if ln["ul"]:
            continue
        for a in ln["words"]:
            if not re.match(r"premium", a["text"], re.I) or a["text"].endswith(":"):
                continue
            band = [w for l in lines if l["page"] == ln["page"] and a["top"] - 16 <= l["top"] <= a["top"] + 4
                    for w in l["words"] if not w["text"].endswith(":")]
            if any(is_money(w) for w in band):
                continue
            band.sort(key=lambda w: w["x0"])
            phrases = []
            for w in band:
                if phrases and w["x0"] - phrases[-1]["x1"] < 14:
                    phrases[-1]["text"] += " " + w["text"]
                    phrases[-1]["x1"] = max(phrases[-1]["x1"], w["x1"])
                else:
                    phrases.append(dict(text=w["text"], x0=w["x0"], x1=w["x1"]))
            for p in phrases:
                t = p["text"].lower()
                p["cx"] = (p["x0"] + p["x1"]) / 2
                if "insurer" in t or "carrier" in t:
                    p["cls"] = "insurer"
                elif "premium" in t:
                    p["cls"] = "premium"
                elif re.search(r"attach|excess|underlying|\bxs\b|\bsir\b|retention", t):
                    p["cls"] = "attachment"
                elif "limit" in t:
                    p["cls"] = "limit"
                else:
                    p["cls"] = None
            classes = {p["cls"] for p in phrases if p["cls"]}
            if "insurer" in classes or "limit" not in classes:
                continue
            bottom = max(w["bottom"] for w in band)
            below = [w for l in lines if l["page"] == ln["page"] and bottom < l["top"] <= bottom + 55
                     for w in l["words"] if is_money(w)]
            cands = [p for p in phrases if p["cls"]]
            out = {}
            for m in sorted(below, key=lambda w: w["top"]):
                mcx = (m["x0"] + m["x1"]) / 2
                p = min(cands, key=lambda p: abs(p["cx"] - mcx))
                if m["text"].startswith("("):
                    out.setdefault("sir", money(m["text"]))
                else:
                    out.setdefault(p["cls"], money(m["text"]))
            if "limit" in out:
                return out
    return {}


def header_value_table(doc):
    """Column tables with the headers above a row of amounts and no colon, e.g.
         Limit of Liability          Attachment Point          (Allianz)
         $10,000,000                 $60,000,000
    or a primary's 'Aggregate Limit of Liability ... | Retention | Sub-limit ...' row (Zurich).
    Returns {'limit', 'attachment', 'retention', 'premium'} for the first such row on the letter's own terms."""
    lines = doc.lines
    for i, ln in own_lines(doc):
        monies = [w for w in ln["words"] if is_money(w)]
        if not monies or len(monies) != len(ln["words"]) and any(re.search(r"[A-Za-z]{3}", w["text"]) for w in ln["words"]):
            continue
        heads = []
        for j in range(i - 1, max(-1, i - 7), -1):
            hl = lines[j]
            if hl["page"] != ln["page"] or ln["top"] - hl["top"] > 70 or hl["ul"] or hl["ulrow"]:
                break
            if any(is_money(w) for w in hl["words"]):
                break
            heads.extend(hl["words"])
        if not heads:
            continue
        cols = {id(m): [] for m in monies}
        for w in heads:
            cx = (w["x0"] + w["x1"]) / 2
            m = min(monies, key=lambda m: abs((m["x0"] + m["x1"]) / 2 - cx))
            if abs((m["x0"] + m["x1"]) / 2 - cx) < 110:
                cols[id(m)].append(w)
        hdr_text = " ".join(w["text"] for w in heads).lower()
        if re.search(r"\binsurer\b|\bcarrier\b|\bcompany\b", hdr_text):
            continue                                       # an underlying / followed-policy schedule
        out = {}
        for m in monies:
            ws = sorted(cols[id(m)], key=lambda w: (round(w["top"]), w["x0"]))
            t = " ".join(w["text"] for w in ws).lower()
            if not t:
                continue
            if re.search(r"sub-?\s?limit|separate|retired|each director|additional|side a", t):
                continue
            if "premium" in t:
                k = "premium"
            elif re.search(r"attach|excess of|underlying", t):
                k = "attachment"
            elif re.search(r"retention|deductible|\bsir\b", t):
                k = "retention"
            elif "limit" in t:
                k = "limit"
            else:
                continue
            out.setdefault(k, money(m["text"]))
        if "limit" in out or "attachment" in out:
            return out
    return {}


# ---------------------------------------------------------------------------
# Label helpers
# ---------------------------------------------------------------------------
def own_lines(doc):
    for i, ln in enumerate(doc.lines):
        if not ln["ul"] and not ln["ulrow"]:
            yield i, ln


def label_amount(doc, label, exclude=None, next_line=False):
    rx = re.compile(r"(?:^|\s)(" + label + r")\s*[:=]?\s*\**\s*" + AMT, re.I)
    rx_label_only = re.compile(r"(?:^|\s)(" + label + r")(?:\s+[A-Za-z&/(),\-]+){0,5}\s*[:=]?\s*\**\s*$", re.I)
    for i, ln in own_lines(doc):
        for m in rx.finditer(ln["text"]):
            pre = ln["text"][max(0, m.start() - 35): m.start(1)].lower() + m.group(1).lower()
            if exclude and re.search(exclude, pre):
                continue
            return money(m.group(2)), i
        if next_line and rx_label_only.search(ln["text"]) and i + 1 < len(doc.lines):
            nm = re.match(r"^\s*" + AMT, doc.lines[i + 1]["text"])
            if nm:
                return money(nm.group(1)), i
    return None, None


def label_text(doc, label, i_from=0):
    """Value after 'label:' on the same line, up to the next column gap."""
    rx = re.compile(r"(?:^|\s{2,}|\b)(" + label + r")\s*:\s*(.*?)(?=\s{3,}|$)", re.I)
    for i, ln in enumerate(doc.lines):
        if i < i_from:
            continue
        m = rx.search(ln["text"])
        if m:
            yield i, m


def value_near_label(doc, li, lab_c0, lab_c1, first_only=False):
    """Multi-line value of a label whose text spans chars lab_c0:lab_c1 of line li:
    words right of the label on its line and on the lines just above / below,
    staying in the value column."""
    ln = doc.lines[li]
    lws = [w for w in ln["words"] if w.get("c1", 0) > lab_c0 and w.get("c0", 0) < lab_c1]
    if not lws:
        return ""
    lx0, lx1 = lws[0]["x0"], lws[-1]["x1"]
    segs = []
    order = (li, li - 1, li + 1) if first_only else (li - 1, li, li + 1)
    for j in order:
        if j < 0 or j >= len(doc.lines):
            continue
        l = doc.lines[j]
        if l["page"] != ln["page"] or abs(l["top"] - ln["top"]) > 14:
            continue
        lo = lx1 - 2 if j == li else lx0 - 6
        cand = [w for w in l["words"] if w["x0"] >= lo]
        if not cand or cand[0]["x0"] > lx1 + 150:
            continue
        seg = [cand[0]]
        for w in cand[1:]:
            if w["x0"] - seg[-1]["x1"] > 30:
                break
            seg.append(w)
        txt = " ".join(w["text"] for w in seg)
        if first_only and (txt.endswith(":") or re.search(r"\w+:\s*$", txt)):
            continue
        segs.append(txt)
        if first_only:
            break
    return " ".join(segs)


# ---------------------------------------------------------------------------
# Field extractors
# ---------------------------------------------------------------------------
INSURER_LABELS = (r"insurance carrier|insuring company|insurance company|issuing company|issuing insurer|"
                  r"insurer|issued by|carrier|company name")


def j_is_new_label(v):
    """A line that starts another label block (Policy Period, Premium...) ends a multi-line value."""
    return bool(re.match(r"^\s*(?:policy period|policy #|policy number|premium|limit|retention|insured|forms?)\b", v, re.I))


def valid_insurer(v):
    return bool(v) and bool(COMPANY_WORD.search(v)) and not re.search(r"policy number|limit of|premium", v, re.I)


WRITING_LABEL = re.compile(r"^\s*(?:writing|issuing|insuring|underwriting|admitted|surplus lines)\s+(?:company|carrier|insurer)\b\s*:?", re.I)


def find_insurer(doc):
    for i, ln in enumerate(doc.lines[:60]):
        m = WRITING_LABEL.match(ln["text"])
        if not m or ln["ul"]:
            continue
        for v in [ln["text"][m.end():]] + [doc.lines[j]["text"] for j in range(i + 1, min(i + 3, len(doc.lines)))]:
            nm, at = name_in(v)
            if nm and valid_insurer(v):
                return clean_insurer(nm)
            if j_is_new_label(v):
                break
    for i, m in label_text(doc, INSURER_LABELS):
        ln = doc.lines[i]
        if ln["ul"] or re.search(r"followed", ln["text"][:m.start(1)], re.I):
            continue
        v = m.group(2)
        nm, at = name_in(v)
        if not (nm and valid_insurer(v)):
            v = value_near_label(doc, i, m.start(1), m.end(1))
            nm, at = name_in(v)
        if nm and valid_insurer(v):
            return clean_insurer(v[at:] if at < 3 else nm)
    flat = re.sub(r"\s+", " ", doc.text)
    m = re.search(r"on behalf of (?:the )?", flat, re.I)
    while m:
        nm, at = name_in(flat[m.end():m.end() + 120])
        if nm and at == 0:
            return clean_insurer(nm)
        m = re.compile(r"on behalf of (?:the )?", re.I).search(flat, m.end())
    for ln in doc.lines:
        sc = smart_case(ln["text"])
        m = re.search(INSURER_NAME.pattern + r"\s+(?:agrees to issue|is pleased to|hereby (?:binds|quotes|offers))", sc)
        if m:
            return clean_insurer(ln["text"][m.start(1):m.end(1)])
    for ln in doc.lines[:15]:
        nm, _ = name_in(ln["text"])
        if nm:
            return clean_insurer(nm)
    return None


POLVAL = re.compile(r"^((?:[A-Z]{1,6}[ \-])?[A-Z0-9][A-Z0-9\-]*(?: [A-Z0-9][A-Z0-9\-]*){0,3})(?=\s{3,}|\s*$|\.\s|,|\s+[A-Z][a-z])")
OLD_POL_LABEL = re.compile(r"(?:expiring|previous|prior|renewal of|replacement of)\s*(?:policy\s*)?(?:number|no\.?|#)?\s*[:#.]?\s*", re.I)
NEW_POL_LABEL = re.compile(r"(?:^|\s{3,})policy\s*(?:number|no\.?|#)\s*[:#.]?\s*", re.I)


def _polval(text, pos):
    m = POLVAL.match(text[pos:])
    if m and re.search(r"\d", m.group(1)) and len(m.group(1).strip()) >= 6:
        return m.group(1).strip()
    return None


def find_policy_numbers(doc):
    """(new policy number, expiring / renewal policy number)"""
    new, old = None, None
    for ln in doc.lines:
        if ln["ul"] or ln["page"] > 3:
            continue
        t = ln["text"]
        for m in OLD_POL_LABEL.finditer(t):
            v = _polval(t, m.end())
            if v and not old:
                old = v
        for m in NEW_POL_LABEL.finditer(t):
            if OLD_POL_LABEL.search(t[max(0, m.start() - 25):m.end()]):
                continue
            v = _polval(t, m.end())
            if v and not new:
                new = v
    if new and old and new.replace(" ", "") == old.replace(" ", ""):
        new = None
    return new, old


def find_named_insured(doc):
    for lab in (r"named insured", r"insured name", r"insured", r"applicant name", r"applicant", r"policyholder",
                r"account", r"quote for insurance", r"parent company", r"re"):
        v = _insured_for(doc, lab)
        if v:
            return v
    return None


ADDRESSY = re.compile(r"\b(?:street|st\.|avenue|ave\.?|road|rd\.|drive|suite|floor|boulevard|blvd|center|centre|plaza|"
                      r"parkway|pkwy|way|lane|p\.?o\.? box)\b|^\d+\s", re.I)


def block_first_line(doc, li, lab_end):
    """Topmost line of the value block to the right of a label on line li."""
    ln = doc.lines[li]
    lab_words = [w for w in ln["words"] if w.get("c0", 0) < lab_end]
    x_min = (lab_words[-1]["x1"] if lab_words else 0) + 2
    best = None
    for j in range(li - 1, max(-1, li - 4), -1):
        l = doc.lines[j]
        if l["page"] != ln["page"] or ln["top"] - l["top"] > 26:
            break
        ws = [w for w in l["words"] if w["x0"] >= x_min]
        if not ws or len(ws) != len(l["words"]):
            break
        best = " ".join(w["text"] for w in ws)
    if best and not ADDRESSY.search(best):
        return best.strip(" ,")
    return None


def _insured_for(doc, lab):
    for i, m in label_text(doc, lab):
        if doc.lines[i]["ul"]:
            continue
        v = m.group(2).strip()
        if re.search(r":\s*$", v):
            v = ""
        if not v:
            v = value_near_label(doc, i, m.start(1), m.end(1), first_only=True)
        if not v and i + 1 < len(doc.lines):
            v = re.split(r"\s{3,}", doc.lines[i + 1]["text"].strip())[0]
        if v and ADDRESSY.search(v) and not m.group(2).strip():
            # label centred on a multi-line name + address block: the name is the block's first line
            v = block_first_line(doc, i, m.end(1)) or v
        if not v or re.match(r"^\d", v) or re.search(r"address|limit|liability|excess|\$|claim|quote no|binder", v, re.I):
            continue
        v = re.split(r"\s{3,}|\s+renewal of|\s+expiring", v, flags=re.I)[0].strip(" ,")
        if len(v) >= 3 and re.search(r"[A-Za-z]", v):
            return v
    return None


def find_period(doc):
    rx = re.compile(r"(?:policy period|policy term|insurance contract term|policy dates?|proposed policy period)", re.I)
    for i, ln in enumerate(doc.lines):
        if ln["ul"] or not rx.search(ln["text"]):
            continue
        blob = " ".join(doc.lines[j]["text"] for j in range(i, min(i + 4, len(doc.lines))))
        ds = DATE_RE.findall(blob[rx.search(ln["text"]).start():])
        if len(ds) < 2 and i > 0:
            ds = DATE_RE.findall(doc.lines[i - 1]["text"]) + ds
        if len(ds) >= 2:
            return f"{iso_date(ds[0])} to {iso_date(ds[1])}"
    a = re.search(r"(?:effective|inception) date\*?\s*:?\s*" + DATE_RE.pattern, doc.text, re.I)
    b = re.search(r"expiration date\*?\s*:?\s*" + DATE_RE.pattern, doc.text, re.I)
    if a and b:
        return f"{iso_date(a.group(1))} to {iso_date(b.group(1))}"
    return None


def find_retention(doc):
    lines = doc.lines
    for i, ln in enumerate(lines):
        t = ln["text"]
        m = re.match(r"^\s*(?:primary policy\s+)?(?:underlying\s+)?(?:sir\(?s?\)?|retentions?|self[- ]insured retention)"
                     r"(?:\s+(?:each|per)\s+(?:loss|claim))?\s*:\s*(.*)$", t, re.I)
        if not m:
            continue
        amts = [money(x) for x in MONEY_ANY.findall(m.group(1))]
        j = i + 1
        while not amts and j < len(lines) and j <= i + 10:
            nt = lines[j]["text"]
            if re.match(r"^\s*[A-Z][A-Za-z ()/&]{2,40}:", nt):
                break
            if re.match(r"^\s*\(?\$", nt):
                k = j
                while k < len(lines) and k <= i + 12 and not re.match(r"^\s*[A-Z][A-Za-z ()/&]{2,40}:", lines[k]["text"]):
                    if re.match(r"^\s*\(?\$", lines[k]["text"]):
                        amts.append(money(MONEY_ANY.match(lines[k]["text"].strip()).group(0)))
                    k += 1
                break
            j += 1
        amts = [a for a in amts if a is not None]
        if amts:
            return max(amts), "stated retention / SIR"
    return None, None


DO_PART = re.compile(r"^\s*(?:directors\s*(?:&|and)\s*officers|d\s*&\s*o\b|management liability\b(?!\s+binder))", re.I)
OTHER_PART = re.compile(r"^\s*(?:employment practices|epl\b|fiduciary|crime|cyber|kidnap|errors|e&o|media|"
                        r"policy aggregate|premium|forms?\b|subjectivities)", re.I)
CORP_RET = re.compile(r"insuring (?:agreement|clause)\s*(?:I\.?\s*)?[BC]\b|indemnif|company|entity|organi[sz]ation|corporate|"
                      r"securities", re.I)


def do_part_table(doc):
    """Primary binders that list limits and retentions by coverage part.
    Returns (D&O limit, largest corporate D&O retention)."""
    limit, rets, inside = None, [], False
    for i, ln in own_lines(doc):
        t = ln["text"]
        if DO_PART.match(t):
            inside = True
            amts = [money(x) for x in MONEY_ANY.findall(t)]
            big = [a for a in amts if a and a >= 100_000]
            if big and limit is None:
                limit = big[0]
            continue
        if inside and OTHER_PART.match(t):
            inside = False
            if limit is not None:
                break
            continue
        if inside and CORP_RET.search(t) and not re.search(r"insured person", t, re.I):
            rets += [a for a in (money(x) for x in MONEY_ANY.findall(t)) if a is not None]
    return limit, (max(rets) if rets else None)


OPT_LIMIT = re.compile(r"limit of liability\s*:?\s*" + r"(\$\s?[\d,]+(?:\.\d+)?)" + r"\s*(?:in\s+the\s+aggregate\s+)?(?:excess of|xs|x/s)\s*" +
                       r"(\$\s?[\d,]+(?:\.\d+)?)", re.I)
OPT_PREM = re.compile(r"(?:total\s+)?premium\s*:?\s*(\$\s?[\d,]+(?:\.\d+)?)", re.I)


def quote_options(doc):
    """Letters quoting several limit options ('QUOTE OPTION 1 - $5M ... OPTION 2 - $10M').
    Returns [(limit, attachment, premium)] in letter order, or [] when there is one option."""
    if not re.search(r"\boption\s*(?:#\s*)?2\b", doc.text, re.I):
        return []
    opts = []
    for _, ln in own_lines(doc):
        t = ln["text"]
        m = OPT_LIMIT.search(t)
        if m:
            opts.append([money(m.group(1)), money(m.group(2)), None])
            continue
        p = OPT_PREM.search(t)
        if p and opts and opts[-1][2] is None and not re.search(r"terrorism|tria|minimum|earned", t, re.I):
            opts[-1][2] = money(p.group(1))
    opts = [tuple(o) for o in opts if o[0]]
    return opts if len({o[0] for o in opts}) > 1 else []


def find_followed_form(doc):
    m = re.search(r"followed (?:form|policy)\s*:\s*(?:insurer\s*:)?\s*(?:follow form of\s+)?([^\n]+)", doc.text, re.I)
    if not m:
        return None
    v = m.group(1)
    mm = INSURER_NAME.search(v) or LLOYDS_NAME.search(v)
    return clean_insurer(mm.group(1)) if mm else None


SIDE_A = re.compile(r"(?:excess|lead)\s+side\s*a\b|side\s*a\s+(?:dic|only|directors|d&o|liability|policy|coverage|"
                    r"insurance|excess|follow)|d&o\s*[-:]\s*side\s*a\b|\ba[- ]side\s+only\b|difference[- ]in[- ]conditions"
                    r"|\bside\s*a\s+d&o", re.I)
COV_LABELS = (r"coverage(?:/line of business)?|type of coverage|line of coverage|insurance coverage|product|covering|"
              r"policy type|coverage type|policy|policy form|policy coverage form|coverage part")


def detect_coverages(doc):
    cov = {c: False for c in COVERAGE_COLS}
    labels = []
    for i, m in label_text(doc, COV_LABELS):
        if not doc.lines[i]["ul"]:
            labels.append(m.group(2))
    titles = [l["text"] for l in doc.lines[:40] if re.search(r"quot|binder|proposal", l["text"], re.I)]
    cov_text = " | ".join(labels + titles)
    own_text = "\n".join(l["text"] for _, l in own_lines(doc))
    strong = bool(SIDE_A.search(cov_text) or SIDE_A.search(own_text))
    if strong:
        cov["D&O Side A Only"] = True
    for col, pat in {"EPL": r"employment practices", "Fiduciary": r"fiduciary", "Crime": r"\bcrime\b|fidelity",
                     "Cyber": r"\bcyber|network security", "E&O": r"errors (?:and|&) omissions|\be&o\b|tech(?:nology)? e&o"}.items():
        if re.search(pat, cov_text, re.I):
            cov[col] = True
    # coverage parts with their own limit in this policy's limit table ("Employment Practices  $5,000,000")
    for _, l in own_lines(doc):
        for col, pat in {"EPL": r"employment practices|\bepl\b", "Fiduciary": r"fiduciary", "Crime": r"crime|fidelity",
                         "Cyber": r"cyber"}.items():
            if re.match(r"^\s*(?:" + pat + r")\b[^$]{0,60}\$\s?\d{1,3}(?:,\d{3}){2,}", l["text"], re.I):
                cov[col] = True
    explicit = strong or any(cov.values())
    if not strong and re.search(r"directors (?:and|&) officers|\bd&o\b|boardroom|management liability", own_text[:8000], re.I):
        if re.search(r"insuring (?:clause|agreement)\s*(?:I\.)?\s*C\b|securities claim|entity coverage|"
                     r"company (?:coverage|protection)|organization coverage", own_text[:8000], re.I):
            cov["D&O A,B,C"] = True
            explicit = True
        else:
            cov["D&O A&B"] = True
    return cov, ("stated in letter" if explicit else "default")


LINE_PATS = {"EPL": r"employment practices|\bepl\b|\bepli\b", "Fiduciary": r"fiduciary|\bfid\b", "Crime": r"\bcrime\b|fidelity",
             "Cyber": r"\bcyber|network security", "E&O": r"errors (?:and|&) omissions|\be&o\b"}


def line_mentions(doc, fname):
    """Non-D&O lines named in the file name, the letter's title lines or its coverage labels."""
    labels = [m.group(2) for i, m in label_text(doc, COV_LABELS) if not doc.lines[i]["ul"]]
    titles = [l["text"] for l in doc.lines[:40] if re.search(r"quot|binder|proposal|indication", l["text"], re.I)]
    blob = " | ".join(labels + titles + [fname.replace("_", " ")])
    return {col for col, pat in LINE_PATS.items() if re.search(pat, blob, re.I)}


def filename_hints(fname):
    """(limit, part_of, attachment) from broker names like '10M_po_50M_xs_25M', '$5M xs $10M', 'Primary $5M'."""
    f = fname.replace("_", " ")
    num = r"\$?(\d+(?:\.\d+)?)\s*M"
    m = re.search(num + r"\s*(?:po|p/o|part of)\s*" + num + r"\s*(?:xs|x/s|excess of)\s*" + num, f, re.I)
    if m:
        return float(m.group(1)) * 1e6, float(m.group(2)) * 1e6, float(m.group(3)) * 1e6
    m = re.search(num + r"\s*(?:xs|x/s|excess of)\s*" + num, f, re.I)
    if m:
        return float(m.group(1)) * 1e6, None, float(m.group(2)) * 1e6
    m = re.search(r"Primary\s*" + num, f, re.I)
    if m:
        return float(m.group(1)) * 1e6, None, 0.0
    return None, None, None


# ---------------------------------------------------------------------------
# Underlying schedule rows (for cross-checks and an inferred primary)
# ---------------------------------------------------------------------------
def row_insurer(doc, li):
    for j in (li, li - 1):
        if j < 0:
            continue
        t = doc.lines[j]["text"]
        nm, _ = name_in(t)
        if nm:
            return clean_insurer(nm)
        if j == li and re.match(r"^\s*\(?\$", t) is None:
            break
    return None


def underlying_rows(doc, own_key):
    rows = []
    for ph in find_phrases(doc):
        ln = doc.lines[ph["line"]]
        name = row_insurer(doc, ph["line"])
        if not name or carrier_key(name) == own_key:
            continue
        hdr = header_classes(doc, ph["line"], max_up=200)
        li, lk = ph["last"]
        att = ph["att"]
        if att is None:
            for k, w in enumerate(doc.lines[li]["words"]):
                if k > lk and is_money(w) and (li, k) not in ph["used"]:
                    cx = (w["x0"] + w["x1"]) / 2
                    c = [(abs(x - cx), cl) for x, cl in hdr if cl in ("premium", "attachment")]
                    if c and min(c)[1] == "attachment":
                        att = money(w["text"])
                        break
        rows.append(dict(insurer=name, limit=ph["limit"], part_of=ph["part_of"], att=att, line=ph["line"]))
    return rows


def ul_policy_refs(doc, own_key):
    """(insurer, policy number) pairs listed in underlying schedules."""
    out = []
    for ln in doc.lines:
        if not (ln["ul"] or ln["ulrow"]):
            continue
        nm, at = name_in(ln["text"])
        if not nm or carrier_key(nm) == own_key:
            continue
        rest = ln["text"][at + len(nm):]
        m = re.search(r"(?:^|\s)((?=[A-Z0-9\-]*\d)(?=[A-Z0-9\-]*[A-Z])[A-Z0-9][A-Z0-9\-]{5,})(?=\s|$)", rest)
        if m and not re.match(r"^(?:PF|ALL|TRIA|CC|IL|PEO|F\d|AFB)", m.group(1)):
            out.append((clean_insurer(nm), m.group(1)))
    return out


def primary_refs(doc):
    out = []
    lines = doc.lines
    for i, ln in enumerate(lines):
        t = ln["text"]
        amts = [money(w["text"]) for w in ln["words"] if is_money(w)] if ln["words"] else \
            [money(x) for x in MONEY_ANY.findall(t)]
        if not amts:
            continue
        hit = bool(re.match(r"^\s*(?:primary\b|followed policy\b)", t, re.I) or re.search(r"\(followed policy\)|\bprimary\b", t, re.I))
        start = i
        if not hit:
            for j in (i - 1, i - 2):
                if j >= 0 and re.match(r"^\s*primary(?: policy)?(?: \(followed\))?\s*:?", lines[j]["text"], re.I) \
                        and not MONEY_ANY.search(lines[j]["text"]):
                    hit, start = True, j
                    break
        if not hit:
            continue
        if not (ln["ul"] or ln["ulrow"] or start != i):
            continue
        name = None
        for j in range(i, start - 1, -1):
            nm, _ = name_in(lines[j]["text"])
            if nm:
                name = clean_insurer(nm)
                break
        lim = next((a for a in amts if a >= 1_000_000), None)
        if lim is None:
            continue
        prem = None
        if len(amts) >= 2 and 0 < amts[-1] < lim:
            hdr_txt = " ".join(lines[j]["text"] for j in range(max(0, i - 12), i))
            if re.search(r"premium", hdr_txt, re.I):
                prem = amts[-1]
        out.append(dict(insurer=name, limit=lim, premium=prem))
    return out


# ---------------------------------------------------------------------------
# Layer record and letter parser
# ---------------------------------------------------------------------------
@dataclass
class Layer:
    source: str
    insurer: Optional[str] = None
    policy_number: Optional[str] = None
    expiring_policy: Optional[str] = None
    limit: Optional[float] = None
    attachment: Optional[float] = None
    part_of: Optional[float] = None
    premium: Optional[float] = None
    retention: Optional[float] = None
    period: Optional[str] = None
    named_insured: Optional[str] = None
    followed_form_insurer: Optional[str] = None
    coverages: dict = field(default_factory=dict)
    coverage_basis: str = ""
    lines_named: set = field(default_factory=set)
    options: list = field(default_factory=list)
    is_primary: bool = False
    inferred: bool = False
    read_mode: str = "words"
    ul_rows: list = field(default_factory=list)
    ul_policies: list = field(default_factory=list)
    primary_refs: list = field(default_factory=list)
    notes: list = field(default_factory=list)
    qs_block: Optional[int] = None
    followed: str = "No"
    derived_attachment: Optional[float] = None
    path: Optional[str] = None


def parse_letter(path, doc=None) -> Layer:
    fname = os.path.basename(path)
    L = Layer(source=fname)
    L.path = path
    if doc is None:
        doc = Doc(read_words(path))
    if len(doc.text.strip()) < 200:
        L.notes.append("No text layer: OCR the PDF in Adobe and re-run")
        apply_filename(L)
        return L

    L.insurer = find_insurer(doc)
    own_key = carrier_key(L.insurer or "")
    L.policy_number, L.expiring_policy = find_policy_numbers(doc)
    L.named_insured = find_named_insured(doc)
    L.period = find_period(doc)
    L.followed_form_insurer = find_followed_form(doc)

    ph = own_phrase(doc, own_key)
    if ph:
        L.limit, L.part_of, L.attachment, L.premium = ph["limit"], ph["part_of"], ph["att"], ph["premium"]
    else:
        tbl = own_layer_table(doc)
        L.limit, L.attachment, L.premium = tbl.get("limit"), tbl.get("attachment"), tbl.get("premium")
        if tbl.get("sir") is not None:
            L.retention = tbl["sir"]

    if L.limit is None:
        L.limit, _ = label_amount(doc, r"(?:aggregate |total layer |maximum aggregate |policy )?limits?(?:\s*\(s\))? of(?: liability| insurance)?|^limit",
                                  next_line=True)
    hv = header_value_table(doc)
    if L.limit is None and hv.get("limit") is not None:
        L.limit = hv["limit"]
    if L.attachment is None and hv.get("attachment") is not None:
        L.attachment = hv["attachment"]
    part_limit, part_ret = do_part_table(doc)
    if L.limit is None and part_limit is not None:
        L.limit = part_limit
    if L.part_of is None:
        L.part_of, _ = label_amount(doc, r"part of")
        if L.part_of is None:
            m = re.search(r"(?:participation|share)(?:\s+(?:proportion|percentage|percent))?\s*:?\s*(\d+(?:\.\d+)?)\s*%", doc.text, re.I)
            if m and L.limit and 0 < float(m.group(1)) < 100:
                L.part_of = round(L.limit / (float(m.group(1)) / 100.0))
    if L.attachment is None:
        L.attachment, _ = label_amount(doc, r"attachment(?: point)?|excess of|total underlying limits?|underlying limits?")
    share = re.search(r"\bshare\s*:\s*" + AMT, "\n".join(l["text"] for _, l in own_lines(doc)), re.I)
    if share:
        L.premium = money(share.group(1))
    if L.premium is None:
        L.premium, _ = label_amount(
            doc, r"(?:[a-z]+\s+){0,2}premium(?:\s+(?:quoted|due))?",
            exclude=r"terrorism|tria|discovery|extension|run-?off|additional|minimum|deposit|\bnet\b|tax|surcharge|"
                    r"followed|underlying|earned|reinstat|optional|for the")
    if L.part_of is not None and L.limit is not None and abs(L.part_of - L.limit) < 1:
        L.part_of = None

    is_excess = bool(re.search(r"excess (?:liability|policy|insurance|follow|side a|edge|products|quotation)|followed (?:form|policy)|"
                               r"follow form|schedule of underlying|underlying (?:insurance|limits)|\bXDO\b|\bDIC\b", doc.text[:6000], re.I))
    if L.attachment is None and not is_excess:
        L.attachment = 0.0
    L.is_primary = (L.attachment == 0)

    if L.retention is None:
        L.retention, _ = find_retention(doc)
    if L.retention is None and L.is_primary and part_ret is not None:
        L.retention = part_ret
    if L.retention is None and L.is_primary and hv.get("retention") is not None:
        L.retention = hv["retention"]

    apply_filename(L)
    L.coverages, L.coverage_basis = detect_coverages(doc)
    L.lines_named = line_mentions(doc, fname)
    L.options = quote_options(doc)
    if L.options:
        L.notes.append(f"{len(L.options)} limit options quoted: " + "; ".join(
            f"option {k + 1}: {o[0]:,.0f} xs {o[1]:,.0f} for {o[2]:,.0f}" if o[2] else f"option {k + 1}: {o[0]:,.0f} xs {o[1]:,.0f}"
            for k, o in enumerate(L.options)))
    L.ul_rows = underlying_rows(doc, own_key)
    L.ul_policies = ul_policy_refs(doc, own_key)
    L.primary_refs = primary_refs(doc)

    for fld in ["insurer", "limit", "premium", "attachment"]:
        if getattr(L, fld) is None:
            L.notes.append(f"{fld.capitalize()} not found: fill manually")
    return L


def apply_filename(L):
    lim, po, att = filename_hints(L.source)
    if lim is None:
        return
    if L.limit is None:
        L.limit = lim
        L.notes.append("Limit taken from file name")
    elif abs(L.limit - lim) > 1:
        L.notes.append(f"Limit {L.limit:,.0f} differs from file name ({lim:,.0f})")
    if po is not None:
        if L.part_of is None:
            L.part_of = po
            L.notes.append("Part-of taken from file name")
        elif abs(L.part_of - po) > 1:
            L.notes.append(f"Part-of {L.part_of:,.0f} differs from file name ({po:,.0f})")
    if L.attachment is None:
        L.attachment = att
        L.is_primary = (att == 0)
        L.notes.append("Attachment taken from file name")
    elif abs(L.attachment - att) > 1:
        L.notes.append(f"Attachment {L.attachment:,.0f} differs from file name ({att:,.0f})")


# ---------------------------------------------------------------------------
# Tower assembly and cross-checks
# ---------------------------------------------------------------------------
def _mode(vals):
    vals = [v for v in vals if v is not None]
    if not vals:
        return None
    return Counter(vals).most_common(1)[0][0]


def infer_primary(layers):
    """No primary letter: rebuild the primary row from the underlying schedules in the excess letters."""
    known = [l for l in layers if l.attachment is not None]
    if not known or any(l.attachment == 0 for l in known):
        return None
    low = min(l.attachment for l in known)
    refs = [(l, r) for l in layers for r in l.primary_refs if r["limit"] and abs(r["limit"] - low) < 1]
    if not refs:
        return None
    names = [r["insurer"] for _, r in refs if r["insurer"]]
    groups = Counter(carrier_key(n) for n in names)
    name = None
    if groups:
        top = groups.most_common(1)[0][0]
        name = Counter(n for n in names if carrier_key(n) == top).most_common(1)[0][0]
    prem = _mode([r["premium"] for _, r in refs])
    srcs = sorted({l.insurer or l.source for l, _ in refs})
    P = Layer(source="(no letter: from underlying schedules)", insurer=name, limit=low, attachment=0.0,
              premium=prem, is_primary=True, inferred=True)
    P.notes.append(f"No primary letter uploaded; built from the underlying schedules in {len(srcs)} letters "
                   f"({', '.join(s.split(' Insurance')[0] for s in srcs[:6])}{'...' if len(srcs) > 6 else ''})")
    if prem is None:
        P.notes.append("Primary premium not stated in any letter: fill manually")
    return P


def dedupe_layers(layers, notes):
    """Same carrier quoting the same layer twice (e.g. 'Quote' and 'Quote_v2'): keep the newest file."""
    kept, idx = [], {}
    for l in layers:
        k = (carrier_key(l.insurer), l.attachment, l.limit) if (l.insurer and l.attachment is not None and l.limit) else None
        if k is None or k not in idx:
            if k is not None:
                idx[k] = len(kept)
            kept.append(l)
            continue
        old = kept[idx[k]]
        stamp = lambda x: (os.path.getmtime(x.path) if getattr(x, "path", None) and os.path.exists(x.path) else 0, x.source)
        if stamp(l) > stamp(old):
            notes.append(f"Skipped {old.source}: same carrier and layer as {l.source} (older file)")
            kept[idx[k]] = l
        else:
            notes.append(f"Skipped {l.source}: same carrier and layer as {old.source} (older file)")
    return kept


def build_tower(layers):
    notes = []
    layers = dedupe_layers(layers, notes)
    P = infer_primary(layers)
    if P:
        layers = layers + [P]
    # letters quoting several limit options: take the one matching the layer size used in the rest of the tower
    others = [l.limit for l in layers if l.limit and not l.options and not l.part_of]
    typical = _mode(others) if others else None
    for l in layers:
        if not l.options:
            continue
        k = None
        if typical is not None and not (l.limit and abs(l.limit - typical) < 1):
            k = next((k for k, o in enumerate(l.options) if abs(o[0] - typical) < 1), None)
        if k is None:
            l.notes.append("Used option 1; check which option is being bound")
        else:
            lim, att, prem = l.options[k]
            l.limit, l.attachment = lim, att if att is not None else l.attachment
            if prem:
                l.premium = prem
            l.notes.append(f"Used option {k + 1} ({lim:,.0f}) to match the other layers; check with the broker")

    layers = sorted(layers, key=lambda l: (l.attachment if l.attachment is not None else 1e18, l.inferred is False))

    # quota share blocks: layers sharing an attachment, or an explicit part-of
    groups, order = {}, []
    for l in layers:
        if l.attachment not in groups:
            groups[l.attachment] = []
            order.append(l.attachment)
        groups[l.attachment].append(l)
    block = 0
    for att in order:
        grp = groups[att]
        if att is None:
            continue
        if len(grp) > 1 or any(g.part_of for g in grp):
            block += 1
            total = sum(g.limit or 0 for g in grp)
            stated = _mode([g.part_of for g in grp])
            for g in grp:
                g.qs_block = block
                if g.part_of is None:
                    g.part_of = stated or total
            if stated and abs(stated - total) > 1:
                notes.append(f"QS block {block} (attaching at {att:,.0f}): letters state {stated:,.0f} but the "
                             f"{len(grp)} participants received add to {total:,.0f}: missing or extra QS letter?")

    primary = next((l for l in layers if l.attachment == 0), None)

    # coverage: excess layers without an explicit coverage follow the primary
    if primary is not None and primary.inferred:
        explicit = [tuple(k for k, v in l.coverages.items() if v) for l in layers
                    if l is not primary and l.coverage_basis == "stated in letter"]
        top = Counter(explicit).most_common(1)[0][0] if explicit else ("D&O A&B",)
        primary.coverages = {c: c in top for c in COVERAGE_COLS}
        primary.coverage_basis = "majority of excess letters"
    if primary is not None:
        for l in layers:
            if l is primary:
                continue
            explicit = l.coverage_basis == "stated in letter"
            if (primary.inferred and not explicit) or (not primary.inferred and not (explicit and l.coverages.get("D&O Side A Only"))):
                own = l.coverages
                l.coverages = dict(primary.coverages)
                # other lines (EPL, fiduciary...) only where this excess letter names them too
                for col in LINE_PATS:
                    if l.coverages.get(col) and col not in l.lines_named and not own.get(col):
                        l.coverages[col] = False
                l.coverage_basis = "follows primary"

    # followed policy
    for l in layers:
        l.followed = "No"
    ff = _mode([l.followed_form_insurer for l in layers if l.followed_form_insurer])
    hit = None
    if ff:
        hit = next((l for l in layers if l.insurer and carrier_key(l.insurer) == carrier_key(ff)), None)
    (hit or primary or layers[0]).followed = "Yes"

    # retention: primary letter, else what the excess letters state
    retention = primary.retention if (primary is not None and not primary.inferred) else None
    stated = [(l, l.retention) for l in layers if l is not primary and l.retention is not None]
    if retention is None:
        retention = _mode([v for _, v in stated])
        if primary is not None and primary.inferred and retention is not None:
            primary.retention = retention
    for l, v in stated:
        if retention is not None and abs(v - retention) > 1:
            notes.append(f"{l.source}: stated SIR / retention {v:,.0f} vs primary retention {retention:,.0f}")

    # tower continuity and derived attachments (QS blocks count once, at block limit)
    running, prev_att, prev_derived = 0.0, object(), 0.0
    for l in layers:
        if l.attachment is not None and l.attachment == prev_att:
            l.derived_attachment = prev_derived
            continue
        l.derived_attachment = running
        if l.attachment is not None and abs(l.attachment - running) > 1:
            notes.append(f"Gap/overlap: {l.insurer or l.source} attaches at {l.attachment:,.0f}, "
                         f"layers below add to {running:,.0f}: missing letter?")
            running = l.attachment
        running += (l.part_of if l.qs_block else l.limit) or 0
        prev_att, prev_derived = l.attachment, l.derived_attachment

    # underlying schedules in each letter vs the carrier's own letter
    letters = [l for l in layers if not l.inferred]
    for l in letters:
        for r in l.ul_rows:
            k = carrier_key(r["insurer"])
            tgts = [t for t in letters if t is not l and t.insurer and carrier_key(t.insurer) == k]
            if not tgts:
                continue
            t = min(tgts, key=lambda t: abs((t.attachment or 0) - (r["att"] if r["att"] is not None else (t.attachment or 0))))
            who = l.insurer or l.source
            if r["att"] is not None and t.attachment is not None and abs(r["att"] - t.attachment) > 1:
                notes.append(f"{who} schedule lists {r['insurer']} attaching at {r['att']:,.0f}; "
                             f"{t.insurer} letter shows {t.attachment:,.0f}")
            if r["limit"] and t.limit and abs(r["limit"] - t.limit) > 1:
                notes.append(f"{who} schedule lists {r['insurer']} with limit {r['limit']:,.0f}; "
                             f"{t.insurer} letter shows {t.limit:,.0f}")
        for ins, pol in l.ul_policies:
            k = carrier_key(ins)
            t = next((t for t in letters if t is not l and t.insurer and carrier_key(t.insurer) == k and t.policy_number), None)
            if not t:
                continue
            a, b = (re.sub(r"[\s\-]", "", x).upper() for x in (pol, t.policy_number))
            if a != b and not (min(len(a), len(b)) >= 5 and (a.endswith(b) or b.endswith(a)
                                                                    or a.startswith(b) or b.startswith(a))):
                notes.append(f"{l.insurer or l.source} schedule lists {t.insurer} policy {pol}; "
                             f"{t.insurer} letter shows {t.policy_number}")

    # named insured / policy period consistency
    names = {insured_key(l.named_insured) for l in letters if l.named_insured}
    if len(names) > 1:
        notes.append("Named insured differs across letters: " +
                     "; ".join(f"{l.insurer or l.source}: {l.named_insured}" for l in letters if l.named_insured))
    periods = Counter(l.period for l in letters if l.period)
    if len(periods) > 1:
        common = periods.most_common(1)[0][0]
        for l in letters:
            if l.period and l.period != common:
                notes.append(f"{l.insurer or l.source}: policy period {l.period} vs {common} on the other letters")

    seen, out = set(), []
    for n in notes:
        if n not in seen:
            seen.add(n)
            out.append(n)
    return layers, retention, out


# ---------------------------------------------------------------------------
# Built-in template and Excel output
# ---------------------------------------------------------------------------
TEMPLATE_ROWS = 50
TEMPLATE_SHEET = "Underlying schedule"


def build_template(n_rows=0):
    """Recreate the Summary of Underlying Coverages sheet: same columns, formulas
    (with the AK / counter / AL fixes built in), formats and validations. Column T
    (rater link) is left blank since there is no rater workbook to point at."""
    from openpyxl import Workbook
    from openpyxl.styles import Border, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = Workbook()
    ws = wb.active
    ws.title = TEMPLATE_SHEET
    first, last = 3, 2 + max(TEMPLATE_ROWS, n_rows)

    thin = Side(style="thin")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    base = Font(name="Aptos Narrow", size=11)
    hdr = Font(name="Aptos Narrow", size=11, bold=True)
    input_fill = PatternFill("solid", fgColor="D1FFFF")
    helper_fill = PatternFill("solid", fgColor="FFCC99")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.merge_cells("A1:T1")
    ws["A1"] = "Summary of Underlying Coverages"
    ws["A1"].font = Font(name="Aptos Narrow", size=12, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center")

    headers = {
        "A": "Row", "B": "Followed Policy", "C": "Underlying Quota Share Block #", "D": "Insurer",
        "E": "Limit ($)", "F": "Limit of QS Block (if Applicable)", "G": "Attachment/ Retention ($)",
        "H": "Premium ($)", "I": "Underlying Policy Number", "J": "Rate of Underlying",
        "T": "Actual/ Tech x Subjective",
        "AG": "Limit for Export to Schedules of UL & QS Endorsement",
        "AI": "True Layer", "AJ": "Limit Total", "AK": "Premium Total", "AL": "Rate of Underlying",
    }
    cov_in = ["K", "L", "M", "N", "O", "P", "Q", "R", "S"]
    cov_ctr = ["W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE"]
    for cl, name in zip(cov_in, COVERAGE_COLS):
        headers[cl] = name
    for cl, name in zip(cov_ctr, COVERAGE_COLS):
        headers[cl] = name
    for cl, name in headers.items():
        c = ws[f"{cl}2"]
        c.value = name
        c.font = hdr if cl not in ("AG", "AI", "AJ", "AK", "AL") else base
        c.alignment = center
        c.border = box
        if cl in ("AG", "AI", "AJ", "AK", "AL"):
            c.fill = helper_fill
    ws.row_dimensions[2].height = 105

    for r in range(first, last + 1):
        p = r - 1
        ws[f"A{r}"] = r - 2
        ws[f"C{r}"] = "No QS"
        if r == first + 1:
            ws[f"G{r}"] = f"=E{first}"  # primary's G3 holds the retention, so layer 2 attaches at primary limit
        elif r > first:
            ws[f"G{r}"] = (f'=IF(AND(C{p}<>"No QS",C{r}=C{p}),G{p},IF(AND(C{p}<>"No QS",C{r}>C{p}),G{p}+F{p},'
                           f'IF(AND(C{p}<>"No QS",C{r}="No QS"),G{p}+F{p},G{p}+E{p})))')
        if r > first:
            ws[f"J{r}"] = f'=IFERROR(AL{r},"")'
        for ci, cc in zip(cov_in, cov_ctr):
            ws[f"{cc}{r}"] = (f'=IF({ci}{r}="Yes",1,0)' if r == first
                              else f'=IF({ci}{r}="Yes",1+MAX({cc}${first}:{cc}{p}),0)')
        ws[f"AF{r}"] = f"=A{r}"
        ws[f"AG{r}"] = (f'=IF(E{r}<>"",IF(C{r}="No QS",TEXT(E{r},"$#,##;"),'
                        f'TEXT(E{r},"$#,##;")&" Part of "&TEXT(F{r},"$#,##;")),"")')
        ws[f"AI{r}"] = 1 if r == first else f'=IF(C{r}="No QS",1+AI{p},IF(C{p}="No QS",1+AI{p},IF(C{r}>C{p},1+AI{p},AI{p})))'
        ws[f"AJ{r}"] = f'=IF(F{r}="",E{r},F{r})'
        ws[f"AK{r}"] = f'=IF(C{r}="No QS",H{r},SUMIF($AI${first}:$AI${last},AI{r},$H${first}:$H${last}))'
        if r > first:
            ws[f"AL{r}"] = f'=IFERROR(IF(AI{r}<>AI{p},(AK{r}/AJ{r})/(AK{p}/AJ{p}),AL{p}),"")'

        for ci in range(1, 39):
            cl = get_column_letter(ci)
            if cl in ("U", "V", "AH"):
                continue
            c = ws.cell(r, ci)
            c.font = base
            c.border = box
            if cl in ("A", "B", "C", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "J", "T"):
                c.alignment = Alignment(horizontal="center")
            if cl in ("E", "F", "G", "H", "AJ", "AK"):
                c.number_format = '"$"#,##0'
            if cl == "J":
                c.number_format = "0.00%"
            if cl == "AL":
                c.number_format = "0%"
            if cl in ("E", "F", "H") or (cl == "G" and r == first):
                c.fill = input_fill

    dv_yn = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    dv_yn.add(f"B{first}:B{last}")
    for cl in cov_in:
        dv_yn.add(f"{cl}{first}:{cl}{last}")
    dv_amt = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    dv_amt.add(f"E{first}:E{last}")
    dv_ret = DataValidation(type="custom", formula1=f'OR(ISNUMBER(FIND("$",G{first})),ISNUMBER(G{first}))',
                            allow_blank=True, showInputMessage=True, promptTitle="Att/Ret values",
                            prompt="Entire entry will show in forms, the first numeric value will populate in analysis. "
                                   "Ex: $1,000,000 D&O/$500,000 EPL")
    dv_ret.add(f"G{first}")
    for dv in (dv_yn, dv_amt, dv_ret):
        ws.add_data_validation(dv)

    widths = {"A": 6, "B": 10, "C": 12, "D": 44, "E": 14, "F": 14, "G": 22, "H": 14, "I": 22, "J": 10,
              "T": 11, "AG": 30, "AI": 8, "AJ": 14, "AK": 14, "AL": 10}
    for cl in cov_in + cov_ctr:
        widths[cl] = 9
    for cl, w in widths.items():
        ws.column_dimensions[cl].width = w
    ws.freeze_panes = "E3"
    return wb, ws

# ---------------------------------------------------------------------------
# Excel output
# ---------------------------------------------------------------------------
def schedule_last_row(ws, first, n_layers):
    """Last row holding anything under the row-2 headers, capped at TEMPLATE_ROWS, never fewer rows than layers."""
    last_col = max((c.column for c in ws[2] if c.value not in (None, "")), default=38)
    r = first
    for row in range(first, first + TEMPLATE_ROWS):
        if any(ws.cell(row, c).value not in (None, "") for c in range(1, last_col + 1)):
            r = row
    # rows added below the template on an earlier run carry on the Row numbering in column A
    while isinstance(ws.cell(r + 1, 1).value, (int, float)):
        r += 1
    return max(r, first + n_layers - 1)


def extend_rows(ws, last, need):
    """Copy the last schedule row (formulas shifted, styles) down to row `need`."""
    from copy import copy
    from openpyxl.formula.translate import Translator
    max_col = ws.max_column
    for r in range(last + 1, need + 1):
        for c in range(1, max_col + 1):
            src, dst = ws.cell(last, c), ws.cell(r, c)
            v = src.value
            if isinstance(v, str) and v.startswith("="):
                v = Translator(v, origin=src.coordinate).translate_formula(dst.coordinate)
            dst.value = v
            if src.has_style:
                dst._style = copy(src._style)
        ws.cell(r, 1).value = r - 2
    for dv in ws.data_validations.dataValidation:
        for rng in list(dv.sqref.ranges):
            if rng.max_row == last:
                dv.sqref.add(f"{get_column_letter(rng.min_col)}{last + 1}:{get_column_letter(rng.max_col)}{need}")


def find_template_sheet(wb):
    for ws in wb.worksheets:
        if str(ws["A1"].value or "").strip().lower().startswith("summary of underlying"):
            return ws
    return wb.active


def header_map(ws, header_row=2):
    """First occurrence of each header (coverage names repeat in the helper block W:AE)."""
    cols = {}
    for c in ws[header_row]:
        if c.value is None:
            continue
        key = re.sub(r"\s+", " ", str(c.value)).strip()
        cols.setdefault(key, c.column)
    return cols


def write_tower(template_path, out_path, layers, retention, tower_notes):
    if template_path:
        keep_vba = template_path.lower().endswith(".xlsm")
        wb = load_workbook(template_path, keep_vba=keep_vba)
        ws = find_template_sheet(wb)
    else:
        wb, ws = build_template(len(layers))
    H = header_map(ws)

    def col(name):
        for k, v in H.items():
            if k.lower().startswith(name.lower()):
                return v
        raise KeyError(name)

    cB, cC, cD, cE, cF, cG, cH, cI = (col("Followed Policy"), col("Underlying Quota Share"), col("Insurer"),
                                      col("Limit ($)"), col("Limit of QS Block"), col("Attachment"),
                                      col("Premium"), col("Underlying Policy Number"))
    cov_cols = [H[c] for c in COVERAGE_COLS]

    first = 3
    last = schedule_last_row(ws, first, 1)
    added = 0
    if first + len(layers) - 1 > last:
        need = first + len(layers) - 1
        extend_rows(ws, last, need)
        added = need - last if template_path else 0
        last = need

    # clear inputs (constants only; formulas are left alone)
    def is_formula(c):
        return isinstance(c.value, str) and c.value.startswith("=")
    for r in range(first, last + 1):
        for c in [cB, cD, cE, cF, cH, cI] + cov_cols:
            if not is_formula(ws.cell(r, c)):
                ws.cell(r, c).value = None
            ws.cell(r, c).comment = None
        if not is_formula(ws.cell(r, cC)):
            ws.cell(r, cC).value = "No QS"
        if ws.cell(r, 1).value in (None, ""):
            ws.cell(r, 1).value = r - first + 1
    ws.cell(first, cG).value = None


    # restore default attachment formulas below the tower in case a prior run hardcoded them
    for r in range(first + 1, last + 1):
        p = r - 1
        if is_formula(ws.cell(r, cG)):
            continue
        ws.cell(r, cG).value = (f"=E{first}" if r == first + 1 else
                                f'=IF(AND(C{p}<>"No QS",C{r}=C{p}),G{p},IF(AND(C{p}<>"No QS",C{r}>C{p}),G{p}+F{p},'
                                f'IF(AND(C{p}<>"No QS",C{r}="No QS"),G{p}+F{p},G{p}+E{p})))')

    for i, l in enumerate(layers):
        r = first + i
        if i > 0 and l.attachment is not None:
            ws.cell(r, cG).value = l.attachment   # as stated in the letter
        ws.cell(r, cB).value = l.followed
        ws.cell(r, cC).value = l.qs_block if getattr(l, "qs_block", None) else "No QS"
        ws.cell(r, cD).value = l.insurer
        ws.cell(r, cE).value = l.limit
        ws.cell(r, cF).value = l.part_of if getattr(l, "qs_block", None) else None
        ws.cell(r, cH).value = l.premium
        ws.cell(r, cI).value = l.policy_number
        for name, c in zip(COVERAGE_COLS, cov_cols):
            ws.cell(r, c).value = "Yes" if l.coverages.get(name) else None
        if l.inferred:
            ws.cell(r, cD).comment = Comment("No primary letter: row built from the underlying schedules in the "
                                             "excess letters. Check against the primary quote.", "Quote parser")
    ws.cell(first, cG).value = retention

    if FIX_TEMPLATE_FORMULAS:
        # W4:AE4 counters reference their own cell (MAX(W3:W$4)); point them at the row above
        helper = [c for c in range(1, ws.max_column + 1)
                  if str(ws.cell(first + 1, c).value or "").startswith("=IF(") and "1+MAX(" in str(ws.cell(first + 1, c).value)]
        for c in helper:
            L_ = get_column_letter(c)
            f = str(ws.cell(first + 1, c).value)
            ws.cell(first + 1, c).value = f.replace(f"MAX({L_}{first}:{L_}${first + 1})", f"MAX({L_}${first}:{L_}{first})")
        # AL rate helper: blank rows below the tower divide by zero; J already wraps it in IFERROR
        cAL = H.get("Rate of Underlying") and max(c for k, c in
                                                  ((str(x.value or "").strip(), x.column) for x in ws[2])
                                                  if k == "Rate of Underlying")
        if cAL:
            for r in range(first + 1, last + 1):
                f = str(ws.cell(r, cAL).value or "")
                if f.startswith("=IF(") and not f.startswith("=IFERROR("):
                    ws.cell(r, cAL).value = f"=IFERROR({f[1:]},\"\")"
        cAI, cAK = H.get("True Layer"), H.get("Premium Total")
        if cAI and cAK:
            ai, hh = get_column_letter(cAI), get_column_letter(cH)
            for r in range(first, last + 1):
                ws.cell(r, cAK).value = (f'=IF({get_column_letter(cC)}{r}="No QS",{hh}{r},'
                                         f'SUMIF(${ai}${first}:${ai}${last},{ai}{r},${hh}${first}:${hh}${last}))')

    if added:
        tower_notes.append(f"{added} row(s) were added below the template's {TEMPLATE_ROWS}; other rater tabs that read "
                           f"rows 3 to {2 + TEMPLATE_ROWS} will not see them")
    if ADD_REVIEW_SHEET:
        add_review_sheet(wb, ws, layers, retention, tower_notes, first, cG)

    wb.calculation.fullCalcOnLoad = True
    wb.save(out_path)


def add_review_sheet(wb, ws, layers, retention, tower_notes, first, cG):
    if REVIEW_SHEET in wb.sheetnames:
        del wb[REVIEW_SHEET]
    rv = wb.create_sheet(REVIEW_SHEET)
    font = Font(name="Arial", size=10)
    bold = Font(name="Arial", size=10, bold=True)
    hdr_fill = PatternFill("solid", fgColor="1E2761")
    hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    flag_fill = PatternFill("solid", fgColor="FCE4EC")
    inf_fill = PatternFill("solid", fgColor="FFF2CC")

    rv["A1"] = "Quote letter parser review"
    rv["A1"].font = Font(name="Arial", size=12, bold=True)
    rv["A2"] = ("Stated values come from each letter and are written to the schedule. Derived attachment = sum of "
                "limits below; CHECK means a gap, overlap or misread. Yellow rows have no letter.")
    rv["A2"].font = Font(name="Arial", size=9, italic=True)

    heads = ["Row", "Source file", "Insurer", "Policy number", "Expiring / renewal of", "Limit ($)",
             "QS block limit ($)", "Stated attachment ($)", "Derived attachment ($)", "Attachment check",
             "Premium ($)", "Rate on line", "Named insured", "Policy period", "Retention / SIR ($)",
             "Coverage", "Coverage basis", "Notes"]
    for j, h in enumerate(heads, 1):
        c = rv.cell(4, j, h)
        c.font, c.fill = hdr_font, hdr_fill
        c.alignment = Alignment(wrap_text=True, vertical="center")

    for i, l in enumerate(layers):
        r = 5 + i
        vals = [i + 1, l.source, l.insurer, l.policy_number, l.expiring_policy, l.limit,
                l.part_of if l.qs_block else None, l.attachment]
        for j, v in enumerate(vals, 1):
            rv.cell(r, j, v)
        if i == 0:
            rv.cell(r, 9, "n/a (primary)")
            rv.cell(r, 10, "OK" if (l.attachment or 0) == 0 else "CHECK")
        else:
            rv.cell(r, 9, l.derived_attachment)
            rv.cell(r, 10, f'=IF(H{r}="","MISSING",IF(H{r}=I{r},"OK","CHECK"))')
        rv.cell(r, 11, l.premium)
        rv.cell(r, 12, f'=IFERROR(K{r}/F{r},"")')
        rv.cell(r, 13, l.named_insured)
        rv.cell(r, 14, l.period)
        rv.cell(r, 15, l.retention)
        rv.cell(r, 16, ", ".join(k for k, v in l.coverages.items() if v))
        rv.cell(r, 17, l.coverage_basis)
        rv.cell(r, 18, "; ".join(l.notes))
        for j in range(1, len(heads) + 1):
            cell = rv.cell(r, j)
            cell.font = font
            if j in (6, 7, 8, 9, 11, 15):
                cell.number_format = '$#,##0;($#,##0);"-"'
            if j == 12:
                cell.number_format = "0.00%"
            if l.inferred:
                cell.fill = inf_fill
            elif j == 18 and l.notes:
                cell.fill = flag_fill

    r = 6 + len(layers)
    rv.cell(r, 1, "Primary retention written to G3").font = bold
    rv.cell(r, 6, retention).number_format = '$#,##0'
    r += 2
    rv.cell(r, 1, "Cross-checks").font = bold
    r += 1
    if not tower_notes:
        rv.cell(r, 1, "No inconsistencies found across letters").font = font
    for n in tower_notes:
        c = rv.cell(r, 1, n)
        c.font, c.fill = font, flag_fill
        r += 1

    widths = [5, 44, 34, 18, 18, 13, 13, 14, 14, 11, 12, 10, 18, 24, 14, 18, 18, 60]
    for j, w in enumerate(widths, 1):
        rv.column_dimensions[get_column_letter(j)].width = w
    rv.freeze_panes = "C5"


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
def default_output_name(layers):
    ins = next((l.named_insured for l in layers if l.is_primary and l.named_insured), None) or \
        _mode([l.named_insured for l in layers if l.named_insured]) or "Tower"
    if ins.isupper():
        ins = ins.title()
    ins = re.sub(r"[^A-Za-z0-9]+", "_", re.sub(r",?\s+(Inc|LLC|Corp|Ltd|Co)\.?$", "", ins, flags=re.I)).strip("_")
    return f"{ins}_underlying_schedule.xlsx"


def run(pdf_paths, out_path=None, template_path=None):
    """template_path=None builds the schedule from scratch."""
    layers = [parse_letter(p) for p in pdf_paths]
    layers, retention, notes = build_tower(layers)
    if out_path is None:
        out_path = default_output_name(layers)
        if template_path and template_path.lower().endswith(".xlsm"):
            out_path = out_path[:-5] + ".xlsm"
    write_tower(template_path, out_path, layers, retention, notes)
    return layers, retention, notes, out_path


def print_summary(layers, retention, notes):
    print(f"{'#':<3}{'Insurer':<42}{'Limit':>13}{'Attach':>14}{'Premium':>12}  {'Policy #':<20}Followed")
    for i, l in enumerate(layers, 1):
        f = lambda v: f"{v:,.0f}" if v is not None else "?"
        qs = f"QS{l.qs_block}" if l.qs_block else ""
        print(f"{i:<3}{(l.insurer or '?')[:40]:<42}{f(l.limit):>13}{f(l.attachment):>14}{f(l.premium):>12}  "
              f"{qs:<5}{(l.policy_number or ''):<20}{l.followed}{'  (inferred)' if l.inferred else ''}")
    print(f"\nPrimary retention (G3): {retention:,.0f}" if retention is not None else "\nPrimary retention not found")
    for l in layers:
        for n in l.notes:
            print(f"  [{l.source}] {n}")
    if notes:
        print("\nCross-checks:")
        for n in notes:
            print("  - " + n)
