# Contact List Cleaner

**Merge messy customer lists from several sources into one clean, de-duplicated list — ready for your CRM, WhatsApp/SMS tool or mailing list.**

![Clean Contacts sheet: one row per person, international phone format](docs/contacts.webp)

After a few years, most businesses have contacts scattered across a CRM export, event sign-up sheets and website forms. The same customer appears three times with three spellings, phone numbers are in every possible format, and emails are full of typos. This tool fixes it in one command.

## Result on the sample data

| | |
|---|---|
| Rows read from 3 files | **609** |
| Unique contacts after merging | **368** |
| Duplicate rows merged | **241** |
| Email typos fixed (`gmial.com` → `gmail.com`, `exmaple.com` → `example.com`) | **74** |
| Phones converted to one international format | **564** |
| Possible duplicates flagged for a human to check | **20** |

## What it does

| Problem | Before | After |
|---|---|---|
| Name format | `"  HASSAN, ahmed "` | `Ahmed Hassan` |
| Email typos & case | `" Omar.Zaki@EXMAPLE.com"` | `omar.zaki@example.com` |
| Phone formats | `0020-10x-xxx-xxxx`, `010xxxxxxxx`, `(+20) 10xxxxxxxx` | `+2010xxxxxxxx` |
| Same person in 3 files | 3 rows | 1 contact, sources listed |
| Different column names | `Mobile` / `Phone Number` / `tel` | `Phone` |

**How duplicates are found:** two rows are the same person if they share an email **or** a phone number — even when the name is spelled differently. The most complete details are kept from each source.

**Safe by design:** contacts that only *look* alike (same name and company, but different email and phone) are **not** merged automatically. They go to a *Possible Duplicates* sheet for a human to decide. Every original row is traceable in the *Merge Map* sheet.

## Output workbook

- **Summary** — before/after numbers
- **Clean Contacts** — one row per person (ID, name, email, phone, company, city, first seen, sources)
- **Possible Duplicates** — similar names with a similarity score, to review by hand
- **Invalid Values** — emails/phones that could not be fixed, with the file and row they came from
- **Merge Map** — every original row and the contact it became

## Quick start

```bash
pip install -r requirements.txt
python generate_sample_data.py                  # creates random demo lists in data/raw/
python clean_contacts.py --input data/raw --output output/clean_contacts.xlsx
```

| Flag | Default | Description |
|---|---|---|
| `--input` | `data/raw` | Folder with the .xlsx/.csv contact lists |
| `--output` | `output/clean_contacts.xlsx` | Result workbook |
| `--region` | `EG` | Country for numbers without a country code (`SA`, `AE`, `US`, `DE`…) |
| `--similarity` | `90` | Name similarity (0–100) that flags a possible duplicate |

## Tech

Python · pandas · phonenumbers (Google's phone-number library) · RapidFuzz (fuzzy matching) · openpyxl

## Author

Mohamed Gohar — Python automation, data cleaning and Excel reporting.

More projects: [mo-gohar.github.io](https://mo-gohar.github.io)
