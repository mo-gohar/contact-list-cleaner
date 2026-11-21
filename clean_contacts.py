"""
Contact List Cleaner
====================

Merge customer/contact lists from several sources into ONE clean list with
no duplicates - ready to import into a CRM, WhatsApp/SMS tool or mailing list.

What it does automatically:
  1. Reads every .xlsx / .csv in the input folder and matches column names
     ("Mobile", "Phone Number", "tel" -> phone)
  2. Cleans every field
       names   : "  HASSAN, ahmed " -> "Ahmed Hassan"
       emails  : " Omar.Zaki@EXMAPLE.com" -> "omar.zaki@example.com" (fixes common typos)
       phones  : "0020-101-234-5678", "01012345678", "+20 10 1234 5678"
                 -> one international format: +201012345678
  3. Finds the same person across files (same email OR same phone, even if
     the name is spelled differently) and merges them into one record,
     keeping the most complete details and listing every source
  4. Flags - but does NOT auto-merge - contacts that only *look* similar
     (same name + same company, different email/phone) for a human to check
  5. Writes an Excel workbook:
        Summary            - before/after numbers
        Clean Contacts     - the final list (one row per person)
        Possible Duplicates- similar names to review by hand
        Invalid Values     - emails/phones that could not be fixed
        Merge Map          - which original row became which contact

Usage:
    python clean_contacts.py --input data/raw --output output/clean_contacts.xlsx
    python clean_contacts.py --input leads/ --region SA      # Saudi numbers
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
import phonenumbers
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz

COLUMN_ALIASES = {
    "name":    ["name", "fullname", "contactname", "customername", "clientname"],
    "email":   ["email", "emailaddress", "mail"],
    "phone":   ["phone", "phonenumber", "mobile", "mobilenumber", "tel", "telephone", "whatsapp"],
    "company": ["company", "companyname", "organisation", "organization", "business"],
    "city":    ["city", "location", "town", "area"],
    "date":    ["date", "createdon", "created", "registered", "submittedat", "signupdate"],
}
ALIAS_LOOKUP = {a: canon for canon, aliases in COLUMN_ALIASES.items() for a in aliases}

DOMAIN_FIXES = {
    "gmial.com": "gmail.com", "gmai.com": "gmail.com", "gmail.co": "gmail.com",
    "gamil.com": "gmail.com", "gmail.con": "gmail.com",
    "yaho.com": "yahoo.com", "yahoo.co": "yahoo.com", "yahooo.com": "yahoo.com",
    "hotmial.com": "hotmail.com", "hotmail.co": "hotmail.com", "hotmai.com": "hotmail.com",
    "outlok.com": "outlook.com", "outlook.co": "outlook.com",
    # demo domains used by generate_sample_data.py
    "exmaple.com": "example.com", "example.co": "example.com", "examle.com": "example.com",
    "exmaple.net": "example.net", "example.ne": "example.net",
    "exmaple.org": "example.org", "example.og": "example.org",
}
EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")


# ---------------------------------------------------------------- loading
def load_folder(folder: Path) -> pd.DataFrame:
    files = sorted(p for p in folder.iterdir()
                   if p.suffix.lower() in {".xlsx", ".xls", ".csv"} and not p.name.startswith("~$"))
    if not files:
        sys.exit(f"No .xlsx/.csv files in {folder}")
    frames = []
    for path in files:
        raw = pd.read_csv(path, dtype=str) if path.suffix.lower() == ".csv" \
            else pd.read_excel(path, dtype=str)
        mapping = {}
        for col in raw.columns:
            canon = ALIAS_LOOKUP.get(re.sub(r"[^a-z0-9]", "", str(col).lower()))
            if canon and canon not in mapping.values():
                mapping[col] = canon
        df = raw.rename(columns=mapping)[list(mapping.values())].copy()
        for col in COLUMN_ALIASES:
            if col not in df.columns:
                df[col] = pd.NA
        df["source"] = path.name
        df["source_row"] = range(2, len(df) + 2)   # Excel row number (header = row 1)
        frames.append(df)
        print(f"  read {path.name}: {len(df)} rows")
    return pd.concat(frames, ignore_index=True)


# ---------------------------------------------------------------- cleaning
def clean_name(value) -> str | None:
    if pd.isna(value) or not str(value).strip():
        return None
    s = re.sub(r"\s+", " ", str(value)).strip()
    if "," in s:                                     # "Hassan, Ahmed" -> "Ahmed Hassan"
        last, first = [p.strip() for p in s.split(",", 1)]
        s = f"{first} {last}"
    return s.title()


def clean_email(value) -> tuple[str | None, str]:
    """Returns (email or None, status) where status is ok / fixed / invalid / empty."""
    if pd.isna(value) or not str(value).strip():
        return None, "empty"
    s = str(value).strip().lower().replace(" ", "")
    status = "ok"
    if "@" in s:
        user, domain = s.rsplit("@", 1)
        if domain in DOMAIN_FIXES:
            s, status = f"{user}@{DOMAIN_FIXES[domain]}", "fixed"
    if not EMAIL_RE.match(s):
        return None, "invalid"
    return s, status


def clean_phone(value, region: str) -> tuple[str | None, str]:
    """Returns (E.164 phone or None, status)."""
    if pd.isna(value) or not str(value).strip():
        return None, "empty"
    s = str(value).strip()
    if s.endswith(".0"):                       # number read from Excel as float
        s = s[:-2]
    try:
        num = phonenumbers.parse(s, region)
    except phonenumbers.NumberParseException:
        return None, "invalid"
    if not phonenumbers.is_valid_number(num):
        return None, "invalid"
    return phonenumbers.format_number(num, phonenumbers.PhoneNumberFormat.E164), "ok"


# ---------------------------------------------------------------- matching
class UnionFind:
    def __init__(self, n: int):
        self.parent = list(range(n))

    def find(self, i: int) -> int:
        while self.parent[i] != i:
            self.parent[i] = self.parent[self.parent[i]]
            i = self.parent[i]
        return i

    def union(self, a: int, b: int) -> None:
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.parent[rb] = ra


def group_same_person(df: pd.DataFrame) -> pd.Series:
    """Rows sharing an email OR a phone number belong to the same person."""
    uf = UnionFind(len(df))
    for key in ("email_clean", "phone_clean"):
        first_seen: dict[str, int] = {}
        for i, value in enumerate(df[key]):
            if value is None or pd.isna(value):
                continue
            if value in first_seen:
                uf.union(first_seen[value], i)
            else:
                first_seen[value] = i
    return pd.Series([uf.find(i) for i in range(len(df))], index=df.index)


def most_common(series: pd.Series):
    s = series.dropna()
    s = s[s.astype(str).str.strip() != ""]
    return s.value_counts().idxmax() if len(s) else None


def merge_groups(df: pd.DataFrame) -> pd.DataFrame:
    records = []
    for _, g in df.groupby("group", sort=False):
        records.append({
            "Name": most_common(g["name_clean"]),
            "Email": most_common(g["email_clean"]),
            "Phone": most_common(g["phone_clean"]),
            "Company": most_common(g["company"].str.strip() if g["company"].notna().any() else g["company"]),
            "City": most_common(g["city"].str.strip() if g["city"].notna().any() else g["city"]),
            "First Seen": g["date_clean"].min(),
            "Sources": ", ".join(sorted(g["source"].unique())),
            "Records Merged": len(g),
            "_group": g["group"].iloc[0],
        })
    out = pd.DataFrame(records).sort_values(["Name", "Email"], na_position="last").reset_index(drop=True)
    out.insert(0, "Contact ID", [f"C{i:04d}" for i in range(1, len(out) + 1)])
    return out


def find_possible_duplicates(contacts: pd.DataFrame, threshold: int) -> pd.DataFrame:
    """Same company + very similar name, but no shared email/phone -> ask a human."""
    pairs = []
    with_company = contacts[contacts["Company"].notna()]
    for company, g in with_company.groupby("Company"):
        rows = g.to_dict("records")
        for i in range(len(rows)):
            for j in range(i + 1, len(rows)):
                a, b = rows[i], rows[j]
                if not a["Name"] or not b["Name"]:
                    continue
                score = fuzz.token_sort_ratio(a["Name"], b["Name"])
                if score >= threshold:
                    pairs.append({
                        "Similarity": score / 100,
                        "Company": company,
                        "Contact A": a["Contact ID"], "Name A": a["Name"],
                        "Email A": a["Email"], "Phone A": a["Phone"],
                        "Contact B": b["Contact ID"], "Name B": b["Name"],
                        "Email B": b["Email"], "Phone B": b["Phone"],
                    })
    cols = ["Similarity", "Company", "Contact A", "Name A", "Email A", "Phone A",
            "Contact B", "Name B", "Email B", "Phone B"]
    return pd.DataFrame(pairs, columns=cols).sort_values("Similarity", ascending=False)


# ---------------------------------------------------------------- output
NAVY, LIGHT = "1F3A5F", "EAF0F7"


def style_workbook(path: Path) -> None:
    wb = load_workbook(path)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=NAVY)
            c.alignment = Alignment(horizontal="center", vertical="center")
        for r in range(2, ws.max_row + 1):
            if r % 2 == 0:
                for c in ws[r]:
                    c.fill = PatternFill("solid", fgColor=LIGHT)
        for col_cells in ws.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
            ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max(width + 3, 10), 60)
        ws.freeze_panes = "A2"
        if ws.max_row > 1 and ws.title != "Summary":
            ws.auto_filter.ref = ws.dimensions
        for col_cells in ws.columns:
            header = col_cells[0].value
            for c in col_cells[1:]:
                if header == "Similarity":
                    c.number_format = "0%"
                elif header in ("First Seen", "Date"):
                    c.number_format = "yyyy-mm-dd"
    ws = wb["Summary"]
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 14
    wb.save(path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Merge and de-duplicate contact lists.")
    parser.add_argument("--input", default="data/raw")
    parser.add_argument("--output", default="output/clean_contacts.xlsx")
    parser.add_argument("--region", default="EG",
                        help="default country for numbers without a country code (EG, SA, AE, US...)")
    parser.add_argument("--similarity", type=int, default=90,
                        help="name similarity %% (0-100) to flag possible duplicates")
    args = parser.parse_args()

    print("Reading files ...")
    df = load_folder(Path(args.input))
    rows_in = len(df)

    print("Cleaning ...")
    df["name_clean"] = df["name"].map(clean_name)
    df[["email_clean", "email_status"]] = df["email"].apply(lambda v: pd.Series(clean_email(v)))
    df[["phone_clean", "phone_status"]] = df["phone"].apply(
        lambda v: pd.Series(clean_phone(v, args.region)))
    df["date_clean"] = pd.to_datetime(df["date"], errors="coerce", format="mixed")
    for col in ("company", "city"):
        df[col] = df[col].astype("string").str.strip().replace("", pd.NA)

    unreachable = df["email_clean"].isna() & df["phone_clean"].isna()

    print("Matching ...")
    df["group"] = group_same_person(df)
    contacts = merge_groups(df)
    id_by_group = dict(zip(contacts["_group"], contacts["Contact ID"]))
    df["contact_id"] = df["group"].map(id_by_group)
    possible = find_possible_duplicates(contacts, args.similarity)
    contacts = contacts.drop(columns="_group")

    invalid = df[(df["email_status"] == "invalid") | (df["phone_status"] == "invalid")]
    invalid = invalid.assign(
        Problem=lambda d: d.apply(lambda r: ", ".join(
            p for p, bad in [("invalid email", r["email_status"] == "invalid"),
                             ("invalid phone", r["phone_status"] == "invalid")] if bad), axis=1)
    )[["source", "source_row", "contact_id", "Problem", "name", "email", "phone"]]
    invalid.columns = ["Source", "Row", "Contact ID", "Problem", "Name (original)",
                       "Email (original)", "Phone (original)"]

    merge_map = df[["contact_id", "source", "source_row", "name", "email", "phone"]].copy()
    merge_map.columns = ["Contact ID", "Source", "Row", "Name (original)", "Email (original)",
                         "Phone (original)"]
    merge_map = merge_map.sort_values(["Contact ID", "Source"])

    summary = pd.DataFrame([
        ("Rows read (all files)", rows_in),
        ("Unique contacts after merging", len(contacts)),
        ("Duplicate rows merged", rows_in - len(contacts)),
        ("Emails fixed (typos/case/spaces)", int((df["email_status"] == "fixed").sum())),
        ("Phones converted to international format", int((df["phone_status"] == "ok").sum())),
        ("Invalid emails (could not fix)", int((df["email_status"] == "invalid").sum())),
        ("Invalid phones (could not fix)", int((df["phone_status"] == "invalid").sum())),
        ("Rows with no valid email AND no valid phone", int(unreachable.sum())),
        ("Contacts in 2+ files", int(contacts["Sources"].str.contains(",").sum())),
        ("Possible duplicates to review", len(possible)),
    ], columns=["Metric", "Value"])

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        summary.to_excel(xw, sheet_name="Summary", index=False)
        contacts.to_excel(xw, sheet_name="Clean Contacts", index=False)
        possible.to_excel(xw, sheet_name="Possible Duplicates", index=False)
        invalid.to_excel(xw, sheet_name="Invalid Values", index=False)
        merge_map.to_excel(xw, sheet_name="Merge Map", index=False)
    style_workbook(out)

    print()
    for metric, value in summary.itertuples(index=False):
        print(f"  {metric:<45} {value:>6}")
    print(f"\nDone. Saved to {out.resolve()}")


if __name__ == "__main__":
    main()
