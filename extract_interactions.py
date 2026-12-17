#!/usr/bin/env python3
from __future__ import annotations

import argparse
import datetime as dt
import difflib
import json
import re
import shutil
import sys
import urllib.parse
import urllib.request
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
import pandas as pd
import pdfplumber

HERE = Path(__file__).resolve().parent

TEMPLATE_COLUMNS = [
    "taxa1_common", "taxa2_common", "taxa1_scientific", "taxa2_scientific",
    "taxa1_resolution", "taxa2_resolution", "taxa1_group", "taxa2_group",
    "effect_on_tx1", "effect_on_tx2", "interaction", "interaction_confidence",
    "taxa1_lifestage", "taxa2_lifestage", "tx1_life_history_season",
    "tx2_life_history_season", "time_of_year", "year", "elevation", "latitude",
    "longitude", "location", "country", "source_citation", "source_URL",
    "timing_location_excerpt", "interaction_excerpt", "recorder", "entry_date",
    "entry_changes", "notes",
]  

X_TOL = 1  # tight word spacing; pdfplumber's default (3) glues words together in many journals

# --------------------------------------------------------------------------- #
# Editable lookup tables
# --------------------------------------------------------------------------- #
# Diet/guild word -> list of (interaction, partner common name, partner scientific,
#                             partner resolution, partner group, partner life stage)
GUILD_RULES = {
    "insectivore": [("predation", "insects", "Insecta", "class", "invertebrate", "")],
    "invertivore": [("predation", "invertebrates", "", "", "invertebrate", "")],
    "frugivore":   [("herbivory-frugivory", "fruiting plants", "", "", "plant", "fruiting")],
    "granivore":   [("herbivory-granivory", "seeds", "", "", "plant", "seed")],
    "seedeater":   [("herbivory-granivory", "seeds", "", "", "plant", "seed")],
    "nectarivore": [("herbivory-nectivory", "flowering plants", "", "", "plant", "flowering")],
    "folivore":    [("herbivory-folivory", "plants (leaves)", "", "", "plant", "")],
    "herbivore":   [("herbivory", "plants", "", "", "plant", "")],
    "piscivore":   [("predation", "fish", "", "", "fish", "")],
    "carnivore":   [("predation", "vertebrate prey (unspecified)", "", "", "", "")],
    "mycophag":    [("mycophagy", "fungi", "", "", "fungus", "")],
    # omnivores eat a mix of everything: too vague to turn into a single interaction
    "omnivore":    [],
}

# Keyword -> (interaction, role of the focal species) for focal-species tables
KEYWORD_RULES = [
    (r"nest predat", "nest predation", "taxa2"),
    (r"predator", "predation", "taxa2"),
    (r"brood parasit|cowbird host", "brood parasitism", "taxa1"),
    (r"pollinat|flower visit", "pollination", "taxa1"),
    (r"frugivor|fruit", "herbivory-frugivory", "taxa1"),
    (r"seed dispers", "herbivory-endozoochory", "taxa1"),
    (r"granivor|seed", "herbivory-granivory", "taxa1"),
    (r"nectar", "herbivory-nectivory", "taxa1"),
    (r"folivor|leaf|leaves|browse", "herbivory-folivory", "taxa1"),
    (r"parasite|pathogen|infect", "parasitism", "taxa2"),   # focal = host
    (r"\bhost", "parasitism", "taxa1"),                     # focal = parasite
    (r"mixed.?species flock|mixed flock", "facilitation-mixed flocking", "taxa1"),
    (r"compet", "competition-food", "taxa1"),
    (r"diet|prey|food|stomach|pellet|scat|forag", "predation", "taxa1"),
]

GROUP_WORDS = {
    "mammal": "mammal", "bird": "bird", "avian": "bird", "aves": "bird",
    "reptile": "reptile", "lizard": "reptile", "snake": "reptile",
    "amphibian": "amphibian", "frog": "amphibian", "fish": "fish",
    "insect": "invertebrate", "arthropod": "invertebrate", "invertebrate": "invertebrate",
    "spider": "invertebrate", "arachnid": "invertebrate", "beetle": "invertebrate",
    "plant": "plant", "tree": "plant", "fung": "fungus", "alga": "algae",
    "bacteri": "bacteria", "protist": "protist", "virus": "virus",
}


# --------------------------------------------------------------------------- #
# 1. Vocabularies
# --------------------------------------------------------------------------- #
@dataclass
class Vocab:
    resolutions: list[str]
    groups: list[str]
    confidences: list[str]
    life_histories: list[str]
    lifestages_by_group: dict[str, list[str]]
    dropdown_pairs: dict[tuple[str, str], set[str]]   # (g1, g2) -> interactions
    dropdown_interactions: set[str]
    csv: pd.DataFrame                                  # interactions.csv
    definitions: dict[str, str] = field(default_factory=dict)

    @property
    def all_interactions(self) -> set[str]:
        return self.dropdown_interactions | set(self.csv["interaction"])


def _col(ws, col: int) -> list[str]:
    out = []
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, col).value
        if v not in (None, ""):
            out.append(str(v).strip())
    return out


def load_vocab(template: Path, interactions_csv: Path) -> Vocab:
    # data_only=True gives the cached values of the IMPORTRANGE formulas.
    wb = openpyxl.load_workbook(template, data_only=True)
    ws = wb["dropdowns"]
    # Headers: Resolution, Group, Confidence, Intxn Group 1, Intxn Group 2,
    #          Interaction, Group (again, for life stages), Life stages, Life histories
    resolutions = _col(ws, 1)
    groups = _col(ws, 2)
    confidences = _col(ws, 3)
    life_histories = _col(ws, 9)

    lifestages_by_group: dict[str, list[str]] = {}
    pairs: dict[tuple[str, str], set[str]] = {}
    for r in range(2, ws.max_row + 1):
        g, ls = ws.cell(r, 7).value, ws.cell(r, 8).value
        if g and ls:
            lifestages_by_group.setdefault(str(g).strip(), []).append(str(ls).strip())
        g1, g2, it = ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value
        if g1 and g2 and it:
            pairs.setdefault((str(g1).strip(), str(g2).strip()), set()).add(str(it).strip())
    wb.close()

    csv = pd.read_csv(interactions_csv)
    csv.columns = [c.strip() for c in csv.columns]
    for c in ("taxa 1 group", "taxa 2 group", "interaction"):
        csv[c] = csv[c].astype(str).str.strip()
    definitions = {}
    for it, sub in csv.groupby("interaction"):
        definitions[it] = max(sub["definition"].astype(str), key=len)

    return Vocab(
        resolutions=resolutions, groups=groups, confidences=confidences,
        life_histories=life_histories, lifestages_by_group=lifestages_by_group,
        dropdown_pairs=pairs,
        dropdown_interactions={i for s in pairs.values() for i in s},
        csv=csv, definitions=definitions,
    )



# --------------------------------------------------------------------------- #
# 2. Reading tables from the PDF
# --------------------------------------------------------------------------- #
@dataclass
class ParsedTable:
    label: str                 # e.g. "Table 1"
    pages: list[int]
    headers: list[str]         # one per column
    rows: list[list[str]]      # data rows, one string per column
    row_pages: list[int]
    notes: str = ""


HEADER_ROW_RE = re.compile(r"\b(species|taxon|taxa|common name|scientific name|latin name|"
                           r"prey item|host|predator|family|order|guild|diet|status)\b", re.I)
LABEL_RE = re.compile(r"\b(table|appendix|supplementa\w*|annex)\b\s*([A-Z]?\d+[A-Za-z]?\b)?", re.I)


def clean_cell(c) -> str:
    """Join a multi-line cell: 'Gray-necked Wood-\\nRail' -> 'Gray-necked Wood-Rail'."""
    if not c:
        return ""
    lines = [ln.strip() for ln in str(c).split("\n") if ln.strip()]
    out = ""
    for ln in lines:
        if out.endswith("-") and not out.endswith(" -"):
            out += ln
        else:
            out = f"{out} {ln}" if out else ln
    out = re.sub(r"\s+", " ", out).strip()
    # PDF ligatures (fi, fl, ff) often come out with a gap: "Kingfi sher", "fl avigaster"
    return re.sub(r"(?:(?<=\s)|^)(\S*(?:fi|fl|ff)) (?=[a-z])", r"\1", out)


def _lines_with_tops(words: list[dict]) -> list[tuple[float, float, str]]:
    """Group words into text lines -> [(top, bottom, text)]."""
    lines: list[list[dict]] = []
    for w in sorted(words, key=lambda w: (round(w["top"]), w["x0"])):
        if lines and abs(lines[-1][0]["top"] - w["top"]) < 3:
            lines[-1].append(w)
        else:
            lines.append([w])
    return [(min(w["top"] for w in ln), max(w["bottom"] for w in ln),
             " ".join(w["text"] for w in sorted(ln, key=lambda w: w["x0"]))) for ln in lines]


def _keyword_score(text: str, keyword: str) -> int:
    t, kw = text.lower(), keyword.lower().strip()
    score = 10 * t.count(kw)
    for tok in re.findall(r"[a-z0-9]+", kw):
        if len(tok) > 2:
            score += t.count(tok)
    return score


def _is_caption(text: str, label_m) -> bool:
    """'Table 1 (continued)', 'APP ENDIX. CONTINUED.' -> True for the wanted label."""
    squashed = re.sub(r"\s+", "", text)[:40].lower()          # undo letter-spaced capitals
    want = (label_m.group(1) + (label_m.group(2) or "")).lower().replace(" ", "")
    if not squashed.startswith(want):
        return False
    nxt = squashed[len(want):len(want) + 1]
    return not (nxt.isdigit() or (label_m.group(2) is None and nxt.isalnum() and nxt not in "."))


def _caption_line(lines, keyword: str, label_m):
    """Return (top, index) of the line that captions the wanted table on this page."""
    for i, (top, _b, text) in enumerate(lines):
        if label_m:
            if _is_caption(text, label_m):
                return top, i
        elif keyword.lower() in text.lower() and LABEL_RE.match(text.strip()):
            return top, i
    return None, None


def _table_on_page(page, cap_top):
    settings = {"text_x_tolerance": X_TOL}
    tables = [t for t in page.find_tables(settings) if len(t.rows) > 1]  # ruled tables only
    if not tables:
        return None
    if cap_top is not None:
        below = [t for t in tables if t.bbox[1] >= cap_top - 2]
        if below:
            return min(below, key=lambda t: t.bbox[1])
    return max(tables, key=lambda t: len(t.rows))


def _unruled_table(words: list[dict], cap_top) -> tuple[list[str], list[list[str]], str] | None:
    """Read a table drawn without lines by lining words up under its header row."""
    by_line: list[list[dict]] = []
    for w in sorted(words, key=lambda w: (round(w["top"]), w["x0"])):
        if by_line and abs(by_line[-1][0]["top"] - w["top"]) < 3:
            by_line[-1].append(w)
        else:
            by_line.append([w])
    start = cap_top or 0
    def n_groups(ln):   # words separated by real column gaps, not ordinary spaces
        xs = sorted(ln, key=lambda w: w["x0"])
        return 1 + sum(1 for a, b in zip(xs, xs[1:]) if b["x0"] - a["x1"] >= 5)

    hdr = next((ln for ln in by_line
                if ln[0]["top"] >= start and n_groups(ln) >= 3
                and HEADER_ROW_RE.search(" ".join(w["text"] for w in ln))
                and not re.search(r"\d", " ".join(w["text"] for w in ln))), None)
    if hdr is None:
        return None
    hdr_top = hdr[0]["top"]
    cols: list[list] = []                       # [x0, x1, text]
    for w in sorted(hdr, key=lambda w: w["x0"]):
        if cols and w["x0"] - cols[-1][1] < 5:   # "Common Name" is one column
            cols[-1][1], cols[-1][2] = w["x1"], cols[-1][2] + " " + w["text"]
        else:
            cols.append([w["x0"], w["x1"], w["text"]])
    for w in words:                             # stacked headers: "Point" above "Count"
        if hdr_top - 15 < w["top"] < hdr_top - 2:
            mid = (w["x0"] + w["x1"]) / 2
            j = min(range(len(cols)), key=lambda j: abs((cols[j][0] + cols[j][1]) / 2 - mid))
            if abs((cols[j][0] + cols[j][1]) / 2 - mid) < 25:
                cols[j][2] = w["text"] + " " + cols[j][2]
    starts = [c[0] for c in cols]

    def col_of(x: float) -> int:
        return max([k for k, s0 in enumerate(starts) if x >= s0 - 3] or [0])

    rows, notes = [], []
    for ln in by_line:
        if ln[0]["top"] <= hdr_top + 2:
            continue
        cells = [""] * len(cols)
        for w in sorted(ln, key=lambda w: w["x0"]):
            j = col_of(w["x0"])
            cells[j] = f"{cells[j]} {w['text']}".strip()
        filled = [c for c in cells if c]
        text = " ".join(w["text"] for w in ln)
        if len(filled) == 1 and len(text.split()) > 8:       # notes or running text
            notes.append(text)
            continue
        is_mark = lambda c: re.fullmatch(r"[xX✓√•*+\d.,%–\-]+", c)
        if rows and not cells[0] and len(filled) <= 2 and not any(is_mark(c) for c in filled):
            rows[-1] = [clean_cell(f"{a}\n{b}") if b else a for a, b in zip(rows[-1], cells)]
            continue                                         # wrapped cell text
        rows.append([clean_cell(c) for c in cells])
    return [c[2] for c in cols], rows, "\n".join(notes)


def merge_genus_species(t: ParsedTable) -> None:
    """Separate 'Genus' + 'Species' columns -> one 'Scientific name' column."""
    h = [x.strip().lower() for x in t.headers]
    for j in range(len(h) - 1):
        if h[j] == "genus" and re.match(r"^(species|specific epithet|epithet)$", h[j + 1]):
            for r in t.rows:
                g, sp = r[j].strip(), r[j + 1].strip()
                r[j] = f"{g} {sp[:1].lower()}{sp[1:]}".strip() if g and sp else ""
                del r[j + 1]
            t.headers[j] = "Scientific name"
            del t.headers[j + 1]
            return


def _column_ranges(table) -> list[tuple[float, float]]:
    ncol = max(len(r.cells) for r in table.rows)
    ranges = []
    for j in range(ncol):
        xs = [r.cells[j] for r in table.rows if j < len(r.cells) and r.cells[j]]
        ranges.append((min(c[0] for c in xs), max(c[2] for c in xs)) if xs else (0, 0))
    return ranges


def _headers_for(page, table, cap_idx, lines) -> list[str]:
    """Header text per column, read from the words between the caption and the table."""
    top_limit = table.bbox[1] - 120
    if cap_idx is not None:  
        j = cap_idx
        while j < len(lines) and not lines[j][2].rstrip().endswith("."):
            j += 1
        top_limit = lines[min(j, len(lines) - 1)][1] + 0.5
    words = [w for w in page.extract_words(x_tolerance=X_TOL)
             if w["top"] >= top_limit and w["bottom"] <= table.bbox[1] + 1]
    heads = []
    for x0, x1 in _column_ranges(table):
        ws = [w for w in words if x0 - 3 <= w["x0"] < x1 - 1] if x1 > x0 else []
        heads.append(" ".join(w["text"] for w in sorted(ws, key=lambda w: (round(w["top"]), w["x0"]))))
    return heads


def read_tables(pdf_path: Path, keyword: str) -> tuple[str, str, list[ParsedTable]]:
    """Return (front-matter text, full text, tables matching the keyword)."""
    label_m = LABEL_RE.search(keyword)
    label = f"{label_m.group(1).title()} {label_m.group(2) or ''}".strip() if label_m else keyword
    found: list[ParsedTable] = []
    with pdfplumber.open(pdf_path) as pdf:
        texts = [p.extract_text(x_tolerance=X_TOL) or "" for p in pdf.pages]
        if not any(t.strip() for t in texts):
            sys.exit("No text layer found: this looks like a scanned PDF. "
                     "Run OCR first (e.g. `ocrmypdf in.pdf out.pdf`) and try again.")
        if not label_m:  # free-text keyword: only consider the best-scoring pages
            scores = [_keyword_score(t, keyword) for t in texts]
            best = max(scores)
            candidate_pages = {i for i, s in enumerate(scores) if best and s >= best * 0.3}
        else:
            candidate_pages = set(range(len(pdf.pages)))

        current: ParsedTable | None = None
        for i, page in enumerate(pdf.pages):
            words = page.extract_words(x_tolerance=X_TOL)
            lines = _lines_with_tops(words)
            cap_top, cap_idx = _caption_line(lines, keyword, label_m) if i in candidate_pages else (None, None)
            other_caption = any(LABEL_RE.match(t.strip()) for _, _, t in lines) and cap_top is None
            looking = cap_top is not None or current
            table = _table_on_page(page, cap_top) if looking else None
            if looking and cap_top is None and other_caption:
                table, looking = None, None
            heads = rows = None
            if table is not None:
                raw = table.extract(x_tolerance=X_TOL)
                heads = _headers_for(page, table, cap_idx, lines)
                # drop spacer columns that are empty in every row
                keep = [j for j in range(len(heads)) if any(j < len(r) and r[j] for r in raw)]
                rows = [[clean_cell(r[j]) if j < len(r) else "" for j in keep] for r in raw]
                heads = [clean_cell(heads[j]) for j in keep]
                notes = page.crop((0, table.bbox[3], page.width, page.height)).extract_text(x_tolerance=X_TOL) or ""
            elif looking:
                got = _unruled_table(words, cap_top)
                if got:
                    heads, rows, notes = got
            if not rows:
                if current:
                    found.append(current)
                    current = None
                continue
            while rows and HEADER_ROW_RE.search(" ".join(rows[0])) and not re.search(r"\d", " ".join(rows[0])):
                heads = [f"{h} {c}".strip() for h, c in zip(heads, rows[0])]
                rows = rows[1:]
            if not rows:
                continue
            if current and cap_top is None and len(rows[0]) != len(current.headers):
                found.append(current)
                current = None
            if current is None:
                current = ParsedTable(label, [], heads, [], [])
            elif not any(current.headers) and any(heads):
                current.headers = heads
            current.pages.append(i + 1)
            current.rows += rows
            current.row_pages += [i + 1] * len(rows)
            current.notes += "\n" + notes
        if current:
            found.append(current)

    front = "\n".join(texts[:2])
    for t in found:
        merge_genus_species(t)
        print(f"[info] {t.label}: pages {t.pages}, {len(t.rows)} rows")
    return front, "\n".join(texts), found


def parse_legends(notes: str) -> list[dict]:
    """'3 Foraging guild: C, carnivore; I, insectivore' -> {'num': '3', 'name': ..., 'codes': {...}}"""
    text = re.sub(r"\s+", " ", notes)
    heads = list(re.finditer(r"(?:(?<=\s)|^)(?:(\d{1,2})\s+)?([A-Z][A-Za-z /\-]{2,40}):\s", text))
    legends = []
    for k, m in enumerate(heads):
        body = text[m.end(): heads[k + 1].start() if k + 1 < len(heads) else len(text)]
        body = re.sub(r"\([^)]*\)", "", body)
        codes = {}
        for piece in body.split(";"):
            pm = re.match(r"^\s*([A-Za-z0-9]{1,4}|\*+),\s*(.+?)\s*\.?\s*$", piece)
            if pm:
                codes[pm.group(1)] = pm.group(2).strip().rstrip(".")
        if codes:
            legends.append({"num": m.group(1) or "", "name": m.group(2).strip(), "codes": codes})
    return legends


def legend_for_header(header: str, legends: list[dict]) -> dict | None:
    m = re.search(r"[A-Za-z](\d{1,2})$", header.strip())
    if m:
        for lg in legends:
            if lg["num"] == m.group(1):
                return lg
    names = {lg["name"].lower(): lg for lg in legends}
    hit = difflib.get_close_matches(re.sub(r"\d+$", "", header).lower().strip(), list(names), n=1, cutoff=0.6)
    return names[hit[0]] if hit else None


# --------------------------------------------------------------------------- #
# 3. Turning table rows into interaction records
# --------------------------------------------------------------------------- #
SCI_TAIL_RE = re.compile(
    r"^(?:[A-Z][a-z]+|[A-Z]\.)\s+(?:[a-z][a-z\-]{2,}|spp?\.)"
    r"(?:\s+(?:var\.\s+|ssp\.\s+|subsp\.\s+)?[a-z][a-z\-]{2,})?$")
HIGHER_RE = re.compile(r"^[A-Z][a-z]+(?:idae|inae|aceae|oideae|ini|formes|ptera)$")


def split_name(cell: str) -> tuple[str, str]:
    cell = clean_cell(cell)
    if not cell:
        return "", ""
    m = re.match(r"^(?P<c>[^()]+?)\s*\((?P<s>[^()]+)\)$", cell)     # Common (Scientific)
    if m and SCI_TAIL_RE.match(m.group("s").strip()):
        return m.group("c").strip(), m.group("s").strip()
    toks = cell.split(" ")
    for k in range(len(toks)):                                       # Common Scientific
        tail = " ".join(toks[k:])
        if SCI_TAIL_RE.match(tail):
            return " ".join(toks[:k]).strip(" ,;"), tail
    if HIGHER_RE.match(toks[-1]):
        return " ".join(toks[:-1]), toks[-1]
    return "", ""


def expand_abbreviated(sci: str, full_text: str) -> tuple[str, str]:
    """'C. aurantiirostris' -> 'Catharus aurantiirostris' if the paper spells it out once."""
    m = re.match(r"^([A-Z])\.\s+(\S+)(.*)$", sci)
    if not m:
        return sci, ""
    hits = set(re.findall(rf"\b({m.group(1)}[a-z]+)\s+{re.escape(m.group(2))}\b", full_text))
    if len(hits) == 1:
        g = hits.pop()
        return f"{g} {m.group(2)}{m.group(3)}", f"genus '{m.group(1)}.' expanded to {g} from the paper text"
    return sci, f"abbreviated genus '{sci}' in source; full name needed"


def guess_group(text: str) -> str:
    counts = Counter()
    low = text.lower()
    for w, g in GROUP_WORDS.items():
        counts[g] += low.count(w)
    g, n = counts.most_common(1)[0]
    return g if n else ""


def _name_column(t: ParsedTable) -> int:
    scores = [sum(bool(split_name(r[j])[1]) for r in t.rows if j < len(r)) for j in range(len(t.headers))]
    return max(range(len(scores)), key=scores.__getitem__) if scores and max(scores) else -1


def _common_col(t: ParsedTable) -> int:
    return next((j for j, h in enumerate(t.headers) if re.search(r"common|english|vernacular", h, re.I)), -1)


def _blank(**kw) -> dict:
    rec = {c: "" for c in TEMPLATE_COLUMNS}
    rec.update(kw)
    return rec


def interpret_guild_table(t: ParsedTable, name_col: int, diet_col: int, legend: dict | None,
                          group: str, full_text: str, log: Counter) -> list[dict]:
    out = []
    head = t.headers[diet_col] or "diet"
    cc = _common_col(t)
    for row, pg in zip(t.rows, t.row_pages):
        common, sci = split_name(row[name_col])
        if not sci:
            continue
        if not common and cc >= 0:
            common = row[cc]
        sci, abbr_note = expand_abbreviated(sci, full_text)
        cell = row[diet_col] if diet_col < len(row) else ""
        codes = [c for c in re.split(r"[,/;\s]+", cell) if c]
        if not codes:
            log["no diet code"] += 1
            continue
        for code in codes:
            meaning = (legend or {}).get("codes", {}).get(code, code).lower()
            matched = [k for k in GUILD_RULES if k in meaning]
            if not matched:
                log[f"unrecognised guild '{code}' ({meaning})"] += 1
                continue
            for key in matched:
                if not GUILD_RULES[key]:
                    log[f"{key} (too general, skipped)"] += 1
                for inter, pc, ps, pr, pg_group, pls in GUILD_RULES[key]:
                    note = (f"Inferred from diet/guild code '{code}' = {meaning} in {t.label}; "
                            "guild comes from the literature cited by the authors, not observed here; "
                            "partner is a broad food type")
                    if abbr_note:
                        note += "; " + abbr_note
                    out.append(_blank(
                        taxa1_common=common, taxa1_scientific=sci, taxa1_group=group,
                        taxa2_common=pc, taxa2_scientific=ps, taxa2_resolution=pr,
                        taxa2_group=pg_group, taxa2_lifestage=pls, interaction=inter,
                        interaction_excerpt=f"{t.label} (p.{pg}): {common} {sci} | {head}: {code} = {meaning}",
                        notes=note))
                    log[inter] += 1
    return out


def interpret_focal_table(t: ParsedTable, name_col: int, focal: dict, keyword: str,
                          interaction: str | None, focal_role: str | None,
                          partner_group: str, full_text: str) -> list[dict]:
    rule = next(((it, role) for pat, it, role in KEYWORD_RULES if re.search(pat, keyword, re.I)),
                ("predation", "taxa1"))
    interaction, focal_role = interaction or rule[0], focal_role or rule[1]
    print(f"[info] focal-species table: '{interaction}', focal species is {focal_role}")
    out, cur_group = [], partner_group
    for row, pg in zip(t.rows, t.row_pages):
        cells = [c for c in row if c]
        if len(cells) == 1 and len(cells[0].split()) <= 3:     # category rows: "Mammals"
            g = guess_group(cells[0])
            cur_group = g or cur_group
            continue
        common, sci = split_name(row[name_col]) if name_col >= 0 else ("", "")
        if not sci:
            continue
        if not common and _common_col(t) >= 0:
            common = row[_common_col(t)]
        if not common:   # common name in its own column
            for j, c in enumerate(row):
                if j != name_col and re.fullmatch(r"[A-Za-z][A-Za-z' \-]{2,60}", c or ""):
                    common = c
                    break
        sci, abbr_note = expand_abbreviated(sci, full_text)
        partner = {"common": common, "scientific": sci, "group": cur_group}
        t1, t2 = (focal, partner) if focal_role == "taxa1" else (partner, focal)
        out.append(_blank(
            taxa1_common=t1["common"], taxa2_common=t2["common"],
            taxa1_scientific=t1["scientific"], taxa2_scientific=t2["scientific"],
            taxa1_group=t1["group"], taxa2_group=t2["group"], interaction=interaction,
            interaction_excerpt=f"{t.label} (p.{pg}): " + " | ".join(cells),
            notes=abbr_note))
    return out


def interpret_pair_table(t: ParsedTable, cols: list[int], interaction: str | None,
                         keyword: str, vocab_names: set[str], full_text: str) -> list[dict]:
    inter_col = next((j for j, h in enumerate(t.headers) if re.search(r"interact|type|relation", h, re.I)), -1)
    default = interaction or next((it for pat, it, _ in KEYWORD_RULES if re.search(pat, keyword, re.I)), "")
    out = []
    for row, pg in zip(t.rows, t.row_pages):
        (c1, s1), (c2, s2) = split_name(row[cols[0]]), split_name(row[cols[1]])
        if not (s1 and s2):
            continue
        it = row[inter_col].lower() if inter_col >= 0 else default
        out.append(_blank(taxa1_common=c1, taxa1_scientific=s1, taxa2_common=c2, taxa2_scientific=s2,
                          interaction=it,
                          interaction_excerpt=f"{t.label} (p.{pg}): " + " | ".join(c for c in row if c)))
    return out


# --------------------------------------------------------------------------- #
# 4. Validation / normalisation
# --------------------------------------------------------------------------- #
_gbif_cache: dict[str, dict] = {}
GBIF = {"online": True}


def gbif_match(name: str) -> dict:
    if not name:
        return {}
    if name in _gbif_cache:
        return _gbif_cache[name]
    if not GBIF["online"]:
        return {}
    url = "https://api.gbif.org/v1/species/match?" + urllib.parse.urlencode({"name": name})
    try:
        with urllib.request.urlopen(url, timeout=15) as r:
            res = json.load(r)
    except Exception:
        GBIF["online"] = False
        print("[warn] GBIF not reachable: groups/resolutions come from the table and paper text only.")
        res = {}
    _gbif_cache[name] = res
    return res


FISH_CLASSES = {"actinopterygii", "chondrichthyes", "elasmobranchii", "holocephali",
                "sarcopterygii", "petromyzonti", "myxini", "cephalaspidomorphi", "teleostei"}
REPTILE_CLASSES = {"reptilia", "squamata", "testudines", "crocodylia"}
ALGAE_PHYLA = {"chlorophyta", "rhodophyta", "charophyta", "ochrophyta", "phaeophyta"}


def group_from_gbif(m: dict) -> str:
    kingdom = (m.get("kingdom") or "").lower()
    phylum = (m.get("phylum") or "").lower()
    cls = (m.get("class") or "").lower()
    if kingdom == "animalia":
        if cls == "aves": return "bird"
        if cls == "mammalia": return "mammal"
        if cls == "amphibia": return "amphibian"
        if cls in REPTILE_CLASSES: return "reptile"
        if cls in FISH_CLASSES: return "fish"
        return "invertebrate" if phylum != "chordata" or cls else ""
    if phylum in ALGAE_PHYLA or cls == "phaeophyceae": return "algae"
    return {"plantae": "plant", "fungi": "fungus", "bacteria": "bacteria",
            "archaea": "archaea", "viruses": "virus", "protozoa": "protist",
            "chromista": "protist"}.get(kingdom, "")


def resolution_from_name(sci: str) -> str:
    s = sci.strip()
    if not s: return ""
    if re.search(r"\bspp?\.?$", s): return "genus"
    if re.search(r"\b(var\.)\s", s): return "variety"
    if re.search(r"\b(ssp\.|subsp\.)\s", s): return "subspecies"
    if re.search(r"\bcf\.\s", s): return "uncertain species"
    if " x " in s or "×" in s: return "hybrid"
    words = s.split()
    if len(words) == 1:
        for suf, rank in (("idae", "family"), ("inae", "subfamily"), ("aceae", "family"),
                          ("oidea", "superfamily"), ("ini", "tribe"), ("formes", "order")):
            if s.endswith(suf): return rank
        return "genus"
    return "subspecies" if len(words) == 3 else "species"


def _snap(value: str, allowed: list[str]) -> str:
    if not value: return ""
    v = str(value).strip().lower()
    lower = {a.lower(): a for a in allowed}
    if v in lower: return lower[v]
    if v.endswith("s") and v[:-1] in lower: return lower[v[:-1]]  # "birds" -> "bird"
    m = difflib.get_close_matches(v, list(lower), n=1, cutoff=0.8)
    return lower[m[0]] if m else ""


def snap_interaction(name: str, g1: str, g2: str, v: Vocab) -> tuple[str, str]:
    """Return (interaction, note)."""
    n = (name or "").strip().lower()
    if not n:
        return "", "interaction missing"
    allowed = v.dropdown_pairs.get((g1, g2), set()) | v.dropdown_pairs.get((g2, g1), set())
    pool = allowed or v.all_interactions
    if n in pool:
        return n, ""
    # names in interactions.csv that the dropdown merged, e.g. facilitation-feeding/foraging
    for a in pool:
        if "/" in a and any(n == a.split("-")[0] + "-" + p for p in a.split("-", 1)[-1].split("/")):
            return a, ""
    if n.startswith("competition-"):
        return n, ("" if not allowed or "competition" in allowed or any(a.startswith("competition") for a in allowed)
                   else "competition not listed for this group pair")
    if n in v.all_interactions:
        return n, f"'{n}' not in template dropdown for {g1}-{g2}"
    m = difflib.get_close_matches(n, sorted(pool), n=1, cutoff=0.75)
    if m:
        return m[0], f"interaction '{name}' mapped to '{m[0]}'"
    return n, f"interaction '{name}' not in allowed list"


def compute_effects(interaction: str, g1: str, g2: str, proposed: tuple, v: Vocab) -> tuple[object, object, str]:
    df = v.csv
    key = interaction
    if interaction.startswith("competition-") and interaction not in set(df["interaction"]):
        key = "competition-"
    sub = df[df["interaction"] == key]
    if sub.empty and "/" in interaction:  # facilitation-feeding/foraging
        base, opts = interaction.split("-", 1)
        sub = df[df["interaction"].isin([f"{base}-{o}" for o in opts.split("/")])]

    def ok(p):
        return all(x in (-1, 0, 1) for x in p)

    prop = tuple(_to_int(x) for x in proposed) if proposed else (None, None)
    fwd = sub[(sub["taxa 1 group"] == g1) & (sub["taxa 2 group"] == g2)]
    rev = sub[(sub["taxa 1 group"] == g2) & (sub["taxa 2 group"] == g1)]
    if not fwd.empty:
        a, b = int(fwd.iloc[0]["effect on taxa 1"]), int(fwd.iloc[0]["effect on taxa 2"])
        # same group on both sides: the record's own ordering decides who is who
        if g1 == g2 and ok(prop) and prop in {(a, b), (b, a)}:
            return prop[0], prop[1], ""
        return a, b, ""
    if not rev.empty:
        a, b = int(rev.iloc[0]["effect on taxa 1"]), int(rev.iloc[0]["effect on taxa 2"])
        return b, a, ""
    if not sub.empty:
        pairs = {(int(r["effect on taxa 1"]), int(r["effect on taxa 2"])) for _, r in sub.iterrows()}
        if ok(prop) and (prop in pairs or prop[::-1] in pairs):
            return prop[0], prop[1], f"{g1}-{g2} not in interactions.csv for '{interaction}'; effects from text"
        if len(pairs) == 1:
            a, b = pairs.pop()
            return a, b, f"{g1}-{g2} not in interactions.csv for '{interaction}'; effects copied from another group pair, check direction"
    if ok(prop):
        return prop[0], prop[1], "effects not verifiable against interactions.csv"
    return "", "", "effects could not be determined"


def _to_int(x):
    try:
        return int(float(x))
    except (TypeError, ValueError):
        return None


def normalise(records: list[dict], v: Vocab, use_gbif: bool, defaults: dict) -> list[dict]:
    out, seen = [], set()
    today = dt.date.today().isoformat()
    for r in records:
        rec = {c: r.get(c, "") for c in TEMPLATE_COLUMNS}
        rec = {k: ("" if val is None else val) for k, val in rec.items()}
        notes = [str(rec["notes"]).strip()] if rec["notes"] else []

        for t in ("taxa1", "taxa2"):
            sci = str(rec[f"{t}_scientific"]).strip()
            rec[f"{t}_scientific"] = sci
            m = gbif_match(sci) if use_gbif else {}
            if m.get("matchType") in ("EXACT", "FUZZY") and m.get("confidence", 0) >= 80:
                g = group_from_gbif(m)
                given = _snap(rec[f"{t}_group"], v.groups)
                if g and given and g != given:
                    notes.append(f"{t} group: text says {given}, GBIF says {g}")
                rec[f"{t}_group"] = given or g
                rank = (m.get("rank") or "").lower()
                rec[f"{t}_resolution"] = (_snap(rec[f"{t}_resolution"], v.resolutions)
                                          or _snap(rank, v.resolutions) or resolution_from_name(sci))
                if m.get("matchType") == "FUZZY" and m.get("canonicalName"):
                    notes.append(f"{t} name '{sci}' fuzzy-matched GBIF '{m['canonicalName']}'")
            else:
                rec[f"{t}_group"] = _snap(rec[f"{t}_group"], v.groups)
                rec[f"{t}_resolution"] = (_snap(rec[f"{t}_resolution"], v.resolutions)
                                          or resolution_from_name(sci))
                if sci and use_gbif and GBIF["online"] and m.get("matchType") == "NONE":
                    notes.append(f"{t} '{sci}' not matched in GBIF")
            if not rec[f"{t}_group"]:
                notes.append(f"{t} group unknown")

        g1, g2 = rec["taxa1_group"], rec["taxa2_group"]
        rec["interaction"], n = snap_interaction(rec["interaction"], g1, g2, v)
        if n: notes.append(n)
        e1, e2, n = compute_effects(rec["interaction"], g1, g2,
                                    (rec["effect_on_tx1"], rec["effect_on_tx2"]), v)
        rec["effect_on_tx1"], rec["effect_on_tx2"] = e1, e2
        if n: notes.append(n)

        rec["interaction_confidence"] = (_snap(rec["interaction_confidence"], v.confidences)
                                        or defaults.get("interaction_confidence", ""))
        for t, g, ls_col, lh_col in (("taxa1", g1, "taxa1_lifestage", "tx1_life_history_season"),
                                     ("taxa2", g2, "taxa2_lifestage", "tx2_life_history_season")):
            if rec[ls_col]:
                snapped = _snap(rec[ls_col], v.lifestages_by_group.get(g, []))
                if not snapped:
                    notes.append(f"{t} life stage '{rec[ls_col]}' not allowed for {g or 'unknown group'}")
                rec[ls_col] = snapped
            if rec[lh_col]:
                rec[lh_col] = _snap(rec[lh_col], v.life_histories)

        for k, val in defaults.items():
            if rec.get(k, "") == "" and val not in (None, ""):
                rec[k] = val
        for k in ("latitude", "longitude", "elevation", "year"):
            if rec[k] != "":
                num = pd.to_numeric(str(rec[k]).replace(",", ""), errors="coerce")
                if pd.notna(num):
                    rec[k] = int(num) if k == "year" else float(num)
                # ranges such as "2005-2014" are kept as text

        rec["entry_date"] = today
        rec["notes"] = "; ".join(dict.fromkeys(x for x in notes if x))

        key = (rec["taxa1_scientific"].lower(), rec["taxa2_scientific"].lower(), rec["interaction"],
               rec["taxa1_lifestage"], rec["taxa2_lifestage"], str(rec["location"]))
        if key in seen or not (rec["taxa1_scientific"] or rec["taxa1_common"]) \
                or not (rec["taxa2_scientific"] or rec["taxa2_common"]):
            continue
        seen.add(key)
        out.append(rec)
    return out


# --------------------------------------------------------------------------- #
# 5. Write the template
# --------------------------------------------------------------------------- #
def write_template(template: Path, out_path: Path, rows: list[dict]) -> None:
    shutil.copy(template, out_path)
    wb = openpyxl.load_workbook(out_path)  # keep formulas & data validation
    ws = wb["entry"]
    header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_of = {h: i + 1 for i, h in enumerate(header) if h}
    missing = [c for c in TEMPLATE_COLUMNS if c not in col_of]
    if missing:
        sys.exit(f"Template 'entry' sheet is missing columns: {missing}")
    if len(rows) > ws.max_row - 1:
        print(f"[warn] {len(rows)} rows but the template's dropdowns cover rows 2-{ws.max_row}; "
              "extra rows have no dropdowns.")
    for i, rec in enumerate(rows, start=2):
        for c in TEMPLATE_COLUMNS:
            val = rec.get(c, "")
            ws.cell(i, col_of[c]).value = None if val == "" else val
        if "version" in col_of and ws.cell(i, col_of["version"]).value is None:
            ws.cell(i, col_of["version"]).value = f'=IF(COUNTA(A{i}:AE{i}) > 0, "5", "")'
    wb.save(out_path)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def find_citation(front: str) -> tuple[str, str]:
    """Citation and DOI link from the first pages, when the journal prints them."""
    flat = re.sub(r"\s+", " ", front)
    doi_m = re.search(r"\b(10\.\d{4,9}/[^\s;,]+[^\s;,.)])", flat)
    url = f"https://doi.org/{doi_m.group(1)}" if doi_m else ""
    m = re.search(r"(?:How to cite this article|Cite this article as|Citation)[:\s]+(.{20,400}?DOI:?\s*10\.\S+[^\s.])",
                  flat, re.I)
    return (m.group(1).strip() if m else ""), url


def parse_focal(s: str | None) -> dict | None:
    if not s:
        return None
    parts = [p.strip() for p in s.split("|")] + ["", "", ""]
    return {"common": parts[0], "scientific": parts[1], "group": parts[2]}


def find_default(pattern: str, *folders: Path) -> Path | None:
    for folder in folders:
        hits = sorted(folder.glob(pattern))
        if hits:
            return hits[0]
    return None


def main(argv=None) -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf", nargs="?", help="PDF to read (default: first *.pdf next to this script)")
    ap.add_argument("--keyword", "-k", required=True,
                    help='which table to read, e.g. "Table 1", "Appendix S2", "diet", "nest predators"')
    ap.add_argument("--template", help="template xlsx (default: *TEMPLATE*.xlsx next to the script)")
    ap.add_argument("--interactions", help="interactions.csv (default: next to the script)")
    ap.add_argument("--output", "-o", help="output xlsx (default: <pdf>_interactions.xlsx)")
    g = ap.add_argument_group("about the table")
    g.add_argument("--taxa-group", help="group of the species listed in the table (default: guessed)")
    g.add_argument("--focal", help='focal-species tables: "Common name|Scientific name|group"')
    g.add_argument("--interaction", help="force the interaction type for focal/pair tables")
    g.add_argument("--focal-role", choices=["taxa1", "taxa2"], help="force the focal species column")
    g.add_argument("--partner-group", default="", help="default group of the partner species")
    s = ap.add_argument_group("study details copied into every row (optional)")
    for name in ("location", "country", "latitude", "longitude", "elevation", "year", "time-of-year",
                 "timing-location-excerpt", "citation", "url", "recorder"):
        s.add_argument(f"--{name}", default="")
    s.add_argument("--confidence", default="", help="interaction_confidence (default: weak for guild tables)")
    ap.add_argument("--no-gbif", action="store_true", help="skip the online GBIF taxonomy check")
    args = ap.parse_args(argv)

    folders = (HERE, Path.cwd())
    pdf = Path(args.pdf) if args.pdf else find_default("*.pdf", *folders)
    template = Path(args.template) if args.template else find_default("*TEMPLATE*.xlsx", *folders)
    inter = Path(args.interactions) if args.interactions else find_default("interactions.csv", *folders)
    for label, p in (("PDF", pdf), ("template", template), ("interactions.csv", inter)):
        if not p or not p.exists():
            sys.exit(f"Could not find the {label}. Put it next to the script or pass its path.")
    out = Path(args.output) if args.output else pdf.with_name(pdf.stem + "_interactions.xlsx")
    print(f"[info] pdf={pdf.name}  keyword='{args.keyword}'")

    vocab = load_vocab(template, inter)
    front, full_text, tables = read_tables(pdf, args.keyword)
    if not tables:
        sys.exit(f"No table matching '{args.keyword}' was found. Try the exact caption, e.g. 'Table 2'.")

    focal = parse_focal(args.focal)
    records, log, guild_table = [], Counter(), False
    for t in tables:
        name_col = _name_column(t)
        legends = parse_legends(t.notes)
        diet_col, legend = -1, None
        for j, h in enumerate(t.headers):
            lg = legend_for_header(h, legends)
            if re.search(r"guild|diet|trophic|food|feeding", h + " " + (lg or {}).get("name", ""), re.I):
                diet_col, legend = j, lg
                break
        sci_cols = [j for j in range(len(t.headers))
                    if sum(bool(split_name(r[j])[1]) for r in t.rows if j < len(r)) >= 0.4 * len(t.rows)]
        if name_col >= 0 and diet_col >= 0 and not focal:
            group = args.taxa_group or guess_group(" ".join(t.headers) + " " + front)
            print(f"[info] trait/guild table: names in column {name_col + 1}, diet codes in "
                  f"'{t.headers[diet_col]}' ({len((legend or {}).get('codes', {}))} codes from table notes), "
                  f"species group = {group or 'unknown'}")
            records += interpret_guild_table(t, name_col, diet_col, legend, group, full_text, log)
            guild_table = True
        elif focal:
            records += interpret_focal_table(t, name_col, focal, args.keyword, args.interaction,
                                             args.focal_role, args.partner_group or args.taxa_group or "",
                                             full_text)
        elif len(sci_cols) >= 2:
            records += interpret_pair_table(t, sci_cols[:2], args.interaction, args.keyword,
                                            vocab.all_interactions, full_text)
        else:
            n_sp = sum(bool(split_name(r[name_col])[1]) for r in t.rows) if name_col >= 0 else 0
            print(f"[warn] {t.label} lists {n_sp} species with the columns {t.headers}, but has no diet/guild "
                  "column and no second species per row, so it contains no interactions to extract. "
                  "If every species in it interacts with one focal species, rerun with "
                  "--focal \"Common|Scientific|group\".")
    if log:
        print("[info] " + ", ".join(f"{k}: {n}" for k, n in log.items()))

    citation, url = find_citation(front)
    defaults = {
        "location": args.location, "country": args.country, "latitude": args.latitude,
        "longitude": args.longitude, "elevation": args.elevation, "year": args.year,
        "time_of_year": args.time_of_year, "timing_location_excerpt": args.timing_location_excerpt,
        "source_citation": args.citation or citation, "source_URL": args.url or url,
        "recorder": args.recorder,
        "interaction_confidence": args.confidence or ("weak" if guild_table else ""),
    }
    if not records:
        sys.exit("[done] No interaction records found, so no spreadsheet was written.")
    rows = normalise(records, vocab, use_gbif=not args.no_gbif, defaults=defaults)
    write_template(template, out, rows)
    print(f"[done] wrote {len(rows)} rows to {out}")


if __name__ == "__main__":
    main()
