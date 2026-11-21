"""
Generate three overlapping, messy contact lists - the kind a business ends up
with after a few years of CRM exports, event sign-up sheets and website forms.

Problems baked in:
  - the same person appears in several lists (and twice in one list)
  - names in different casing / spacing / "Last, First" order
  - phone numbers in every format: 01012345678, +20 10 1234 5678, 0020-..., 1012345678
  - emails with capitals, spaces and domain typos (exmaple.com, example.co)

All people, emails and numbers are randomly generated. The files are not
stored in the repository: run this script to create them on your computer.
  - invalid emails and phone numbers, empty cells
  - different column names in every file

Usage:
    python generate_sample_data.py          # writes to data/raw/
"""

import argparse
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

FIRST = ["Ahmed", "Mohamed", "Omar", "Youssef", "Karim", "Mostafa", "Ali", "Hassan",
         "Mahmoud", "Tarek", "Nour", "Salma", "Mariam", "Yasmin", "Hana", "Laila",
         "Farida", "Dina", "Rana", "Aya"]
LAST = ["Hassan", "Ibrahim", "Mansour", "El-Sayed", "Fathy", "Abdelrahman", "Saleh",
        "Gaber", "Nabil", "Soliman", "Zaki", "Ashraf", "Kamal", "Fouad", "Shawky"]
COMPANIES = ["Demo Logistics Co.", "Demo Foods Co.", "Demo Tech Co.", "Demo Dental Clinic",
             "Demo Travel Co.", "Demo Steel Co.", "Demo Pharma Co.", "Demo Interiors Co.", "", ""]
CITIES = ["Cairo", "Giza", "Alexandria", "Mansoura", "Tanta", "Hurghada"]
# Reserved demo domains (RFC 2606): no real person can own these addresses.
DOMAINS = ["example.com", "example.net", "example.org"]
TYPO_DOMAINS = {"example.com": ["exmaple.com", "example.co", "examle.com"],
                "example.net": ["exmaple.net", "example.ne"],
                "example.org": ["exmaple.org", "example.og"]}
PREFIXES = ["10", "11", "12", "15"]  # Egyptian mobile operators


def make_person() -> dict:
    first, last = random.choice(FIRST), random.choice(LAST)
    mobile = random.choice(PREFIXES) + f"{random.randint(0, 99_999_999):08d}"
    sep = random.choice([".", "_", ""])
    return {
        "first": first, "last": last,
        "email": f"{first.lower()}{sep}{last.lower().replace('-', '')}"
                 f"{random.randint(1, 99)}@{random.choice(DOMAINS)}",
        "mobile": mobile,
        "company": random.choice(COMPANIES),
        "city": random.choice(CITIES),
    }


def messy_name(p: dict) -> str:
    style = random.random()
    if style < 0.12:
        return f"{p['last']}, {p['first']}"
    if style < 0.24:
        return f"{p['first']} {p['last']}".upper()
    if style < 0.36:
        return f"  {p['first'].lower()}   {p['last'].lower()} "
    return f"{p['first']} {p['last']}"


def messy_email(p: dict) -> str | None:
    r = random.random()
    email = p["email"]
    if r < 0.05:
        return None
    if r < 0.09:
        return email.replace("@", "")            # invalid
    if r < 0.18:
        user, dom = email.split("@")
        return f"{user}@{random.choice(TYPO_DOMAINS[dom])}"
    if r < 0.30:
        return f" {email.upper()} "
    return email


def messy_phone(p: dict) -> str | None:
    m = p["mobile"]
    r = random.random()
    if r < 0.05:
        return None
    if r < 0.08:
        return m[:6]                              # truncated - invalid
    return random.choice([
        f"0{m}",
        f"+20 {m[:2]} {m[2:6]} {m[6:]}",
        f"0020-{m[:3]}-{m[3:6]}-{m[6:]}",
        f"{m}",
        f"(+20) {m}",
        f"0{m[:2]} {m[2:5]} {m[5:]}",
    ])


def row(p: dict, start: date) -> dict:
    return {
        "name": messy_name(p),
        "email": messy_email(p),
        "phone": messy_phone(p),
        "company": p["company"] if random.random() > 0.15 else "",
        "city": p["city"] if random.random() > 0.2 else "",
        "date": start + timedelta(days=random.randint(0, 300)),
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default="data/raw")
    parser.add_argument("--people", type=int, default=420)
    parser.add_argument("--seed", type=int, default=7)
    args = parser.parse_args()
    random.seed(args.seed)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    people = [make_person() for _ in range(args.people)]
    sources = {
        "crm_export.xlsx": ({"name": "Full Name", "email": "Email Address", "phone": "Mobile",
                             "company": "Company", "city": "City", "date": "Created On"},
                            0.65, date(2025, 1, 1)),
        "event_signups.csv": ({"name": "Name", "email": "E-mail", "phone": "Phone Number",
                               "company": "Organisation", "city": "Location", "date": "Registered"},
                              0.40, date(2025, 6, 1)),
        "website_leads.xlsx": ({"name": "contact_name", "email": "email", "phone": "tel",
                                "company": "company_name", "city": "city", "date": "submitted_at"},
                               0.35, date(2025, 9, 1)),
    }
    for fname, (headers, share, start) in sources.items():
        chosen = random.sample(people, int(len(people) * share))
        rows = [row(p, start) for p in chosen]
        # a few people filled the same form twice
        rows += [row(p, start) for p in random.sample(chosen, max(3, len(chosen) // 25))]
        random.shuffle(rows)
        df = pd.DataFrame(rows).rename(columns=headers)
        path = out / fname
        if fname.endswith(".csv"):
            df.to_csv(path, index=False)
        else:
            df.to_excel(path, index=False)
        print(f"wrote {path} ({len(df)} rows)")


if __name__ == "__main__":
    main()
