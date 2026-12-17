"""Excellence agent: builds the excellence-grant search page from ONE keren-style workbook.

Only the sheets listed in SHEET_SPECS are used; every other sheet in the workbook
(including the "Ignore sheets" control tab) is ignored. Shared helpers (ISSN handling,
myName rebuild, item merging, ...) come from generator.py, which belongs to the
journal agent and is intentionally left untouched.
"""
from __future__ import annotations

import json
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd

from generator import (
    choose_preferred_publisher,
    clean,
    detect_processed_name_column,
    find_books_header_row,
    keren_trim_source,
    merge_html_items,
    norm_issn,
    publisher_key,
    rebuild_myname_on_cleaned_workbooks,
    row_has_any_content,
    valid_norm_issn,
    dedupe_issns_prefer_dash,
)


# ---------- Configuration (edit here) ----------

# kind: "journal" (name + ISSN columns), "conference" (name only), "book" (publisher names).
# aliases: accepted workbook sheet names (matched ignoring case and whitespace).
# name_headers: header texts of the name column (journal / conference sheets only).
SHEET_SPECS = [
    {"key": "JCR", "kind": "journal", "aliases": ["JCR 2025 JIF>90", "JCR 2025 >90"], "name_headers": ["journal name"]},
    {"key": "MATH_ERA", "kind": "journal", "aliases": ["Math_ERA"], "name_headers": ["title"]},
    {"key": "HUMANITIES", "kind": "journal", "aliases": ["Humanities"], "name_headers": ["title"]},
    {"key": "LAW", "kind": "journal", "aliases": ["Law"], "name_headers": ["journal name"]},
    {"key": "BUSINESS_ADMIN", "kind": "journal", "aliases": ["Business_Admin (AJG)"], "name_headers": ["journal title"]},
    {"key": "CS_CONFERENCES", "kind": "conference", "aliases": ["CS_Conferences"], "name_headers": ["title"]},
    {"key": "HUM_SS_BOOKS", "kind": "book", "aliases": ["HUM+SS_Books", "Humanities+SS books"]},
    {"key": "LAW_BOOKS", "kind": "book", "aliases": ["LAW_Books"]},
]

# Which sheets a faculty group is checked against. An empty "book" list means no book option.
GROUP_RULES = {
    "experimental": {"article": ["JCR", "MATH_ERA"], "book": []},
    "humanities": {"article": ["JCR", "HUMANITIES"], "book": ["HUM_SS_BOOKS"]},
    "social": {"article": ["JCR"], "book": ["HUM_SS_BOOKS"]},
    "law": {"article": ["JCR", "LAW"], "book": ["LAW_BOOKS"]},
    "business": {"article": ["JCR", "BUSINESS_ADMIN"], "book": ["HUM_SS_BOOKS"]},
    "engineering": {"article": ["JCR", "CS_CONFERENCES"], "book": []},
}

# Dropdown entries, in display order: (Hebrew label, English label, group).
FACULTIES = [
    ('הפקולטה לחקלאות מזון וסביבה ע"ש רוברט ה. סמית', "The Robert H Smith Faculty of Agriculture, Food and Environment", "experimental"),
    ("הפקולטה למדעי הרוח", "Faculty of Humanities", "humanities"),
    ("הפקולטה למשפטים", "Faculty of Law", "law"),
    ("הפקולטה למדעי החברה", "Faculty of Social Sciences", "social"),
    ('בית הספר להנדסה ומדעי המחשב ע"ש רחל וסלים בנין', "The Rachel and Selim Benin School of Engineering and Computer Science", "engineering"),
    ("הפקולטה למתמטיקה ולמדעי הטבע", "Faculty of Science and Mathematics", "experimental"),
    ('בית הספר לחינוך ע"ש שלמה (סימור) פוקס', "The Seymour Fox School of Education", "social"),
    ('בית הספר לעבודה סוציאלית ולרווחה חברתית ע"ש פאול ברוואלד', "The Paul Baerwald School of Social Work and Social Welfare", "social"),
    ("הפקולטה לרפואה", "Faculty of Medicine", "experimental"),
    ("מרכז אדמונד ולילי ספרא למדעי המוח", "Edmond & Lily Safra Center for Brain Sciences", "experimental"),
    ("הפקולטה לרפואת שיניים", "Faculty of Dental Medicine", "experimental"),
    ("בית הספר למנהל עסקים", "The Jerusalem School of Business Administration", "business"),
    ("המכון הבינאוניברסיטאי למדעי הים באילת", "The Interuniversity Institute for Marine Sciences in Eilat", "experimental"),
]


# ---------- Reading / cleaning ----------

def _sheet_token(name: str) -> str:
    return re.sub(r"\s+", "", str(name)).casefold()


def resolve_sheets(sheet_names: list[str], workbook: str) -> dict[str, str]:
    """Map each spec key to the actual sheet name in the workbook; fail clearly if one is missing."""
    by_token = {_sheet_token(s): s for s in sheet_names}
    resolved: dict[str, str] = {}
    missing = []
    for spec in SHEET_SPECS:
        actual = next((by_token[_sheet_token(a)] for a in spec["aliases"] if _sheet_token(a) in by_token), None)
        if actual is None:
            missing.append(spec["aliases"][0])
        else:
            resolved[spec["key"]] = actual
    if missing:
        raise ValueError(
            f'{workbook}: required sheets not found: {", ".join(repr(m) for m in missing)}. '
            f'Available sheets: {", ".join(repr(s) for s in sheet_names)}.'
        )
    return resolved


def _clean_journal_sheet(raw: pd.DataFrame, spec: dict, workbook: str, sheet: str) -> pd.DataFrame:
    wanted = {h.casefold() for h in spec["name_headers"]}
    header_idx = next(
        (i for i in range(len(raw)) if any(clean(v).casefold() in wanted for v in raw.iloc[i].tolist())),
        None,
    )
    if header_idx is None:
        raise ValueError(f'{workbook}: sheet {sheet!r}: could not find a header cell named {spec["name_headers"][0]!r}.')

    headers = [clean(v) for v in raw.iloc[header_idx].tolist()]
    # Trim the footer (the "Source:" block) from the data rows only: a header cell may itself be called "Source".
    body = keren_trim_source(raw.iloc[header_idx + 1:].reset_index(drop=True))
    name_idx = next(i for i, h in enumerate(headers) if h.casefold() in wanted)
    issn_idx = [] if spec["kind"] == "conference" else [i for i, h in enumerate(headers) if h and "issn" in h.casefold()]

    rows = []
    for _, row in body.iterrows():
        name = clean(row.iloc[name_idx])
        issn_values = [clean(row.iloc[i]) for i in issn_idx]
        lname = name.lower()
        if not name or lname.startswith(("http", "source")):
            continue
        if spec["kind"] == "journal":
            has_issn = any(norm_issn(v) for v in issn_values)
            if "book series" in lname:
                continue
            if not has_issn and any(tok in lname for tok in ["series", "collection"]):
                continue
        rows.append([name] + issn_values)

    columns = ["Journal Name"] + [headers[i] for i in issn_idx]
    return pd.DataFrame(rows, columns=columns)


def _book_publishers(raw: pd.DataFrame) -> list[str]:
    """Same publisher extraction as the journal agent's *_Books handling."""
    raw = keren_trim_source(raw)
    header_idx = find_books_header_row(raw)
    if header_idx is not None:
        headers = [clean(x) for x in raw.iloc[header_idx].tolist()]
        body = raw.iloc[header_idx + 1:].copy().reset_index(drop=True)
        body.columns = headers
    else:
        body = raw.copy().reset_index(drop=True)
    if len(body.columns) == 0:
        return []

    publisher_col = next((c for c in body.columns if "publisher" in str(c).strip().lower() or str(c).strip().lower() in {"press", "book publisher"}), None)
    if publisher_col is None:
        publisher_col = body.columns[0]
    # positional access: the header row can produce duplicate column names
    pos = list(body.columns).index(publisher_col)

    names = []
    for _, row in body.iterrows():
        name = clean(row.iloc[pos])
        if not name or name.isdigit():
            continue
        if name.lower() in {"press", "publisher", "book publisher", "journal name", "title"}:
            continue
        names.append(name)
    return names


def clean_excellence_workbook(input_path: str, output_path: str):
    """Returns (cleaned dataframes by actual sheet name, spec by actual sheet name)."""
    workbook = Path(input_path).name
    with pd.ExcelFile(input_path) as xls:
        resolved = resolve_sheets(xls.sheet_names, workbook)

    cleaned: dict[str, pd.DataFrame] = {}
    meta: dict[str, dict] = {}
    for spec in SHEET_SPECS:
        sheet = resolved[spec["key"]]
        raw = pd.read_excel(input_path, sheet_name=sheet, header=None, dtype=str)
        meta[sheet] = spec
        if spec["kind"] == "book":
            groups: dict[tuple[str, ...], list[str]] = defaultdict(list)
            for name in _book_publishers(raw):
                key = publisher_key(name)
                if key:
                    groups[key].append(name)
            values = sorted({choose_preferred_publisher(n) for n in groups.values()}, key=lambda x: x.lower())
            cleaned[sheet] = pd.DataFrame({"Book Publisher": values})
        else:
            cleaned[sheet] = _clean_journal_sheet(raw, spec, workbook, sheet)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet, df in cleaned.items():
            df.to_excel(writer, sheet_name=sheet[:31], index=False)
    return cleaned, meta


# ---------- myName / name_changed ----------

def process_excellence_workbook(cleaned: dict[str, pd.DataFrame], meta: dict[str, dict]) -> dict[str, pd.DataFrame]:
    processed: dict[str, pd.DataFrame] = {}

    journal_dfs = {s: df.copy() for s, df in cleaned.items() if meta[s]["kind"] != "book"}
    rebuild_myname_on_cleaned_workbooks(journal_dfs, {})  # same ISSN-cluster naming as the journal agent

    # Publisher names are unified across the book sheets, so the same publisher gets one display name.
    all_groups: dict[tuple[str, ...], list[str]] = defaultdict(list)
    for sheet, df in cleaned.items():
        if meta[sheet]["kind"] == "book":
            for name in df["Book Publisher"].tolist():
                all_groups[publisher_key(name)].append(name)
    preferred = {key: choose_preferred_publisher(names) for key, names in all_groups.items()}

    for sheet, df in cleaned.items():
        if meta[sheet]["kind"] != "book":
            processed[sheet] = journal_dfs[sheet]
            continue
        out = df.copy()
        out["myName"] = [preferred.get(publisher_key(n), n) for n in out["Book Publisher"]]
        out["name_changed"] = ["X" if clean(a) != clean(b) else "" for a, b in zip(out["Book Publisher"], out["myName"])]
        processed[sheet] = out
    return processed


# ---------- HTML ----------

def faculties_for_html() -> list[dict]:
    out = []
    for i, (label, label_en, group) in enumerate(FACULTIES):
        rules = GROUP_RULES[group]
        out.append({"id": i, "name": label, "nameEn": label_en, "articleSheets": rules["article"], "bookSheets": rules["book"]})
    return out


def build_excellence_html(processed: dict[str, pd.DataFrame], meta: dict[str, dict], output_path: str, template_path: str | None = None) -> str:
    journals_raw, books_raw = [], []

    for sheet, df in processed.items():
        spec = meta[sheet]
        is_book = spec["kind"] == "book"
        name_col = detect_processed_name_column(sheet, list(df.columns))
        issn_cols = [] if is_book else [c for c in df.columns if "issn" in str(c).strip().lower() and c not in {"myName", "name_changed"}]

        for _, row in df.iterrows():
            if not row_has_any_content(row):
                continue
            display_name = clean(row.get("myName")) or clean(row.get(name_col))
            if not display_name:
                continue
            issns = dedupe_issns_prefer_dash([row.get(c) for c in issn_cols if valid_norm_issn(row.get(c))])
            # merge_html_items carries "agreementTabs" through untouched; here it carries the sheet keys.
            record = {
                "displayName": display_name,
                "names": [display_name],
                "displayIssns": issns,
                "searchIssns": issns,
                "kerenTabs": [spec["key"]],
                "agreementTabs": [spec["key"]],
                "sageHasOpenFund": False,
            }
            (books_raw if is_book else journals_raw).append(record)

    def to_items(items):
        return [
            {
                "displayName": it["displayName"],
                "uniqueLabel": it["uniqueLabel"],
                "names": it["names"],
                "normSearchIssns": it["normSearchIssns"],
                "sheets": it["agreementTabs"],
            }
            for it in items
        ]

    books_items = to_items(merge_html_items(books_raw, include_issns=False))
    journals_items = to_items(merge_html_items(journals_raw, include_issns=True))

    template_file = Path(template_path) if template_path else Path(__file__).resolve().parent / "templates" / "excellence_template.html"
    html = template_file.read_text(encoding="utf-8")
    html = (
        html.replace("__BOOKS__", json.dumps(books_items, ensure_ascii=False))
        .replace("__JOURNALS__", json.dumps(journals_items, ensure_ascii=False))
        .replace("__FACULTIES__", json.dumps(faculties_for_html(), ensure_ascii=False))
    )
    Path(output_path).write_text(html, encoding="utf-8")
    return output_path


# ---------- Public API ----------

def generate_excellence_outputs(raw_path: str, output_dir: str, include_cleaned_excels: bool = False) -> dict[str, str]:
    output_root = Path(output_dir)
    output_root.mkdir(parents=True, exist_ok=True)

    ts = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
    cleaned_path = output_root / f"excellence_clean__{ts}.xlsx"
    processed_path = output_root / f"excellence_processed__{ts}.xlsx"
    html_path = output_root / f"excellence_search__{ts}.html"

    cleaned, meta = clean_excellence_workbook(raw_path, str(cleaned_path))
    processed = process_excellence_workbook(cleaned, meta)

    with pd.ExcelWriter(processed_path, engine="openpyxl") as writer:
        for sheet, df in processed.items():
            df.to_excel(writer, sheet_name=sheet[:31], index=False)

    build_excellence_html(processed, meta, str(html_path))

    result = {"html_path": str(html_path)}
    if include_cleaned_excels:
        result["cleaned_xlsx_path"] = str(cleaned_path)
        result["processed_xlsx_path"] = str(processed_path)
    return result
