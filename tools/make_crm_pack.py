#!/usr/bin/env python3
"""Build the new files of the CRM import test pack.

Every person and company is made up. Emails use the reserved .example
domain (RFC 2606). Phones use ranges set aside for fiction: US 555-0100 to
555-0199, UK 020 7946 0000 to 0999 and 07700 900000 to 900999 (Ofcom).

Usage: python3 make_crm_pack.py OUT_DIR
Writes the files under OUT_DIR in their folders. The seed is fixed, so a
rebuild gives the same files.
"""
import csv
import io
import os
import random
import sys

import openpyxl
from openpyxl.styles import Font

OUT = sys.argv[1]
rnd = random.Random(20261212)

FIRST = ["Amara", "Ben", "Chloe", "Dev", "Elena", "Femi", "Grace", "Hugo", "Ines", "Jonas",
         "Kai", "Lena", "Marek", "Nadia", "Omar", "Priya", "Quinn", "Rosa", "Sanjay", "Tara",
         "Uma", "Victor", "Wen", "Yusuf", "Zoe", "Aoife", "Bjorn", "Carmen", "Dmitri", "Eva"]
LAST = ["Adeyemi", "Brennan", "Castillo", "Dubois", "Eriksen", "Fischer", "Gallagher", "Haddad",
        "Iwasaki", "Jensen", "Kowalski", "Lindqvist", "Moreau", "Nakamura", "Okafor", "Petrov",
        "Quintero", "Rossi", "Sato", "Tanaka", "Underwood", "Varga", "Walsh", "Xu", "Yilmaz", "Zielinski"]
COMPANIES = [("Ashbridge", "ashbridge"), ("Bluefield", "bluefield"), ("Copperline", "copperline"),
             ("Elm & Oak", "elm-oak"), ("Harbor Hall", "harborhall"), ("Northwind Labs", "northwindlabs"),
             ("Tidewater", "tidewater"), ("Fernhill Logistics", "fernhill"), ("Kiln Labs", "kilnlabs"),
             ("Brightmoor Health", "brightmoor"), ("Quarry Lane Media", "quarrylane"), ("Saltmarsh Foods", "saltmarsh")]
TITLES = ["Head of Sales", "Sales Manager", "VP Sales", "Account Executive", "SDR", "Marketing Manager",
          "Operations Director", "RevOps Manager", "CEO", "Founder", "CFO", "Office Manager"]
INDUSTRIES = ["Logistics", "Software", "Healthcare", "Media", "Food & Beverage", "Manufacturing"]
BANDS = ["1-10", "11-50", "51-200", "201-500", "501-1000", "1001-5000"]


def person(i):
    f, l = FIRST[i % len(FIRST)], LAST[(i * 7) % len(LAST)]
    co, dom = COMPANIES[(i * 5) % len(COMPANIES)]
    return {"first": f, "last": l, "company": co, "domain": f"{dom}.example",
            "email": f"{f.lower()}.{l.lower()}@{dom}.example",
            "title": TITLES[(i * 3) % len(TITLES)],
            "us_phone": f"+1 415 555 01{i % 100:02d}",
            "uk_mobile": f"+44 7700 900{i % 1000:03d}",
            "uk_line": f"+44 20 7946 0{i % 1000:03d}",
            "industry": INDUSTRIES[i % len(INDUSTRIES)],
            "band": BANDS[i % len(BANDS)]}


def sf18(id15):
    """15-character case-sensitive id to the 18-character form (3-char checksum suffix)."""
    chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZ012345"
    suffix = ""
    for block in range(3):
        bits = 0
        for pos, ch in enumerate(id15[block * 5:block * 5 + 5]):
            if "A" <= ch <= "Z":
                bits |= 1 << pos
        suffix += chars[bits]
    return id15 + suffix


def path(folder, name):
    d = os.path.join(OUT, folder)
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, name)


def write_csv(p, header, rows, encoding="utf-8", newline="\n", delimiter=","):
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator=newline, delimiter=delimiter)
    w.writerow(header)
    w.writerows(rows)
    with open(p, "wb") as fh:
        fh.write(buf.getvalue().encode(encoding))


# 01 file format: encodings Excel and older tools write ----------------------
enc_rows = [["José", "Müller", "jose.muller@ashbridge.example", "Café Lumière", "Zürich"],
            ["Zoë", "Brontë", "zoe.bronte@bluefield.example", "Société Générale Démo", "Montréal"],
            ["Søren", "Ødegård", "soren.odegard@copperline.example", "Nørre Fisk", "København"],
            ["Ángela", "Núñez", "angela.nunez@tidewater.example", "Peña & Hijos", "Málaga"],
            ["François", "Lefèvre", "francois.lefevre@harborhall.example", "Crème Brûlée Co", "Besançon"]]
enc_head = ["First Name", "Last Name", "Email", "Company", "City"]
write_csv(path("01-file-format", "windows-1252-encoded.csv"), enc_head, enc_rows,
          encoding="cp1252", newline="\r\n")
# Excel's "Unicode Text" save: UTF-16 LE with a BOM, tab separated, CRLF.
write_csv(path("01-file-format", "utf16-tab-separated-unicode-text.txt"), enc_head, enc_rows,
          encoding="utf-16", newline="\r\n", delimiter="\t")
# The same file mis-saved with a .csv extension.
write_csv(path("01-file-format", "utf16-tab-separated-named-csv.csv"), enc_head, enc_rows,
          encoding="utf-16", newline="\r\n", delimiter="\t")
# Mixed line endings: CRLF, LF and a lone CR in one file.
with open(path("01-file-format", "mixed-line-endings.csv"), "wb") as fh:
    lines = [",".join(enc_head)] + [",".join(r) for r in enc_rows]
    ends = ["\r\n", "\n", "\r", "\r\n", "\n", "\n"]
    fh.write("".join(l + e for l, e in zip(lines, ends)).encode("utf-8"))
# Trailing empty columns and rows, as Excel writes after cells were formatted.
rows = [[p["first"], p["last"], p["email"], p["company"]] + [""] * 6 for p in map(person, range(12))]
rows += [[""] * 10] * 25
write_csv(path("01-file-format", "trailing-empty-columns-and-rows.csv"),
          ["First Name", "Last Name", "Email", "Company"] + [""] * 6, rows)

# 02 Excel damage: what opening a CSV in Excel and saving it does ------------------
rows = []
for i in range(30):
    p = person(i)
    clean_uk = p["uk_mobile"].replace(" ", "").lstrip("+")       # 447700900012
    rows.append([p["first"], p["last"], p["email"],
                 f"{float(clean_uk):.4E}",   # 4.4770E+11
                 clean_uk[2:],                                  # 7700900012: country code gone, no leading 0
                 f"{float('1' + str(10**14 + i * 7919)):.5E}",   # long IDs as 1.10000E+15
                 str(2100 + i)])                                # Boston zips 02100.. lost their 0
write_csv(path("02-excel-damage", "phones-ids-zips-mangled-by-excel.csv"),
          ["First Name", "Last Name", "Email", "Mobile", "Phone (no country)", "Customer ID", "Zip"], rows,
          newline="\r\n")
# Employee bands Excel turned into dates: 1-10 -> 1-Oct, 11-50 -> Nov-50.
EXCEL_BAND = {"1-10": "1-Oct", "11-50": "Nov-50", "51-200": "51-200", "201-500": "201-500",
              "501-1000": "501-1000", "1001-5000": "1001-5000"}
rows = []
for i in range(24):
    p = person(i)
    rows.append([p["company"], p["domain"], EXCEL_BAND[p["band"]], p["industry"]])
write_csv(path("02-excel-damage", "size-bands-turned-into-dates.csv"),
          ["Company", "Website", "Employees", "Industry"], rows, newline="\r\n")
# Money and numbers stored as text in several locales.
rows = [["Ashbridge", "$1,200.00", "12%", "1200"],
        ["Bluefield", "1.200,00 €", "12 %", "1 200"],
        ["Copperline", "£1,200", "0.12", "'1200"],
        ["Elm & Oak", "1200 USD", "12", "1,200"],
        ["Harbor Hall", "(1,200.00)", "-12%", "-1200"],
        ["Tidewater", "USD 1.2k", "n/a", ""],
        ["Kiln Labs", " 1200 ", "12.0%", "1200.00"]]
write_csv(path("02-excel-damage", "money-and-numbers-as-text.csv"),
          ["Company", "Annual Value", "Discount", "Seats"], rows)

# 03 CRM-style exports ---------------------------------------------------------------
owners = ["Tom Reid", "Ana Costa", "Priya Shah", "Ben Walsh", "Former Employee (Deactivated User)"]
rows = []
for i in range(40):
    p = person(i)
    rows.append([str(1000 + i * 37), p["first"], p["last"], p["email"], p["us_phone"], p["company"],
                 ["Lead", "Marketing Qualified Lead", "Sales Qualified Lead", "Opportunity", "Customer", "subscriber"][i % 6],
                 owners[i % 5], f"2026-0{1 + i % 9}-{10 + i % 18} 0{i % 10}:{(i * 7) % 60:02d}",
                 "" if i % 4 == 0 else f"2026-11-{1 + i % 28:02d}",
                 f"{p['company']};{COMPANIES[(i + 1) % len(COMPANIES)][0]}" if i % 9 == 0 else p["company"]])
write_csv(path("03-crm-exports", "hubspot-style-contacts-export.csv"),
          ["Record ID", "First Name", "Last Name", "Email", "Phone Number", "Company Name",
           "Lifecycle Stage", "Contact owner", "Create Date", "Last Activity Date", "Associated Company"], rows)

rows = []
for i in range(40):
    p = person(i)
    rows.append([p["first"] + " " + p["last"], p["company"],
                 p["email"] if i % 3 else "", f"{p['first'].lower()}{i}@homemail.example" if i % 5 == 0 else "",
                 p["uk_line"] if i % 2 else "", p["uk_mobile"] if i % 3 == 0 else "",
                 p["title"], owners[i % 4]])
write_csv(path("03-crm-exports", "pipedrive-style-people-export.csv"),
          ["Person - Name", "Person - Organization", "Person - Email - Work", "Person - Email - Home",
           "Person - Phone - Work", "Person - Phone - Mobile", "Person - Job title", "Person - Owner"], rows)

# A formatted report saved to Excel: title rows, grouped rows, subtotals, footer.
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Report"
ws.append(["Contacts by Account Owner"])
ws["A1"].font = Font(bold=True, size=14)
ws.append(["As of 12/11/2026 9:14 AM"])
ws.append([])
ws.append(["Account Owner", "Contact ID", "First Name", "Last Name", "Email", "Account Name", "Created Date"])
REPORT_OWNERS = ["Ana Costa", "Ben Walsh", "Tom Reid"]
total = 0
for k, owner in enumerate(REPORT_OWNERS):
    ws.append([owner])
    n = 0
    for i in [j for j in range(15) if j % 3 == k]:
        p = person(i + 40)
        cid15 = f"0035g00000{chr(65 + i)}{chr(97 + i)}{i:02d}Q"
        ws.append(["", sf18(cid15) if i % 2 else cid15, p["first"], p["last"], p["email"], p["company"],
                   f"{1 + i % 12}/{1 + i % 28}/2026"])
        n += 1
    ws.append(["Subtotal", n])
    total += n
ws.append(["Grand Total", total])
ws.append([])
ws.append(["Confidential Information - Do Not Distribute"])
ws.append(["Generated By: Report Bot"])
wb.save(path("03-crm-exports", "salesforce-style-report-with-title-rows-and-subtotals.xlsx"))

# 04 Data provider exports that overlap -----------------------------------------
rows_a, rows_b = [], []
for i in range(50):
    p = person(i + 100)
    rows_a.append([p["first"], p["last"], p["title"], p["company"], p["company"].replace(" & ", " and "),
                   p["email"], ["Verified", "Unverified", "Likely to engage", "Unavailable"][i % 4],
                   p["us_phone"] if i % 2 else "", p["band"].split("-")[1], p["industry"],
                   f"http://www.{p['domain']}", f"https://www.linkedin.example/in/{p['first'].lower()}-{p['last'].lower()}"])
    if i % 2 == 0:  # half the same people in provider B, with conflicts
        rows_b.append([f"{p['first']} {p['last']}".upper() if i % 6 == 0 else f"{p['first']} {p['last']}",
                       p["email"].upper() if i % 8 == 0 else p["email"],
                       TITLES[(i * 3 + 1) % len(TITLES)],  # a different title from provider A
                       p["company"] + (" Ltd" if i % 4 == 0 else ""),
                       p["domain"], p["uk_mobile"] if i % 3 else "", p["band"], "Valid" if i % 5 else "Catch-all"])
for i in range(15):  # people only provider B has
    p = person(i + 200)
    rows_b.append([f"{p['first']} {p['last']}", p["email"], p["title"], p["company"], p["domain"],
                   p["uk_mobile"], p["band"], "Valid"])
write_csv(path("04-data-providers", "provider-a-export.csv"),
          ["First Name", "Last Name", "Title", "Company", "Company Name for Emails", "Email", "Email Status",
           "Corporate Phone", "# Employees", "Industry", "Website", "Person Linkedin Url"], rows_a)
write_csv(path("04-data-providers", "provider-b-export-overlapping.csv"),
          ["Full Name", "Work Email", "Job Title", "Company Name", "Company Domain", "Mobile", "Company Size", "Email Validity"],
          rows_b)

# 05 Cleaning: names, countries, emails, near duplicates -------------------------
names = [("JOHN", "O'BRIEN"), ("mary", "mcdonald"), ("Dr. Anna", "Schmidt-Weber"), ("Luis", "de la Cruz"),
         ("Ji-woo", "PARK"), ("  Tom ", " Reid  "), ("Smith, Jane", ""), ("Robert Jr.", "King"),
         ("Ms Aoife", "Ní Bhriain"), ("Mr. Ian", "MacLeod"), ("N/A", "-"), ("null", "null"), ("", "Okafor"),
         ("Jean-Luc", "van der Berg"), ("ELENA", "d'Angelo"), ("Prof Sam", "Lee PhD")]
countries = ["UK", "U.K.", "United Kingdom", "GB", "England", "Great Britain", "US", "U.S.A.", "USA",
             "United States of America", "america", "Deutschland", "DE", "Germany ", "Ireland", "IE"]
emails = ["jo.smith@ashbridge.example", "Jo.Smith@Ashbridge.example ", "mailto:jo.smith@ashbridge.example",
          "jo smith@ashbridge.example", "jo.smith@ashbridge", "jo.smith@@ashbridge.example",
          "<jo.smith@ashbridge.example>", "Jo Smith <jo.smith@ashbridge.example>",
          "jo.smith@ashbridge.example; j.smith@ashbridge.example", "info@bluefield.example",
          "jo.smith+crm@ashbridge.example", "jo.smith@ashbridge.example.", "", "N/A", "none", "test@test.example"]
write_csv(path("05-cleaning", "names-in-every-shape.csv"), ["First Name", "Last Name", "Company"],
          [[f, l, COMPANIES[i % len(COMPANIES)][0]] for i, (f, l) in enumerate(names)])
write_csv(path("05-cleaning", "countries-in-every-shape.csv"), ["Company", "Country"],
          [[COMPANIES[i % len(COMPANIES)][0], c] for i, c in enumerate(countries)])
write_csv(path("05-cleaning", "emails-in-every-shape.csv"), ["Name", "Email"],
          [["Jo Smith" if "jo" in e.lower() or "smith" in e.lower() else "", e] for e in emails])

rows = []
base = [person(i + 300) for i in range(20)]
for i, p in enumerate(base):
    rows.append([p["first"], p["last"], p["email"], p["company"], p["us_phone"]])
for i, p in enumerate(base[:10]):  # twins of the first ten, each differing a different way
    twin = [p["first"], p["last"], p["email"], p["company"], p["us_phone"]]
    if i == 0: twin[2] = twin[2].upper()
    if i == 1: twin[2] = " " + twin[2] + " "
    if i == 2: twin[0] = twin[0][:-1]                     # Amara -> Amar, same email
    if i == 3: twin[3] = twin[3] + " Ltd"
    if i == 4: twin[4] = twin[4].replace(" ", "").replace("+1", "")
    if i == 5: twin[2] = twin[2].replace("@", "+news@")
    if i == 6: twin = [p["first"].lower(), p["last"].lower(), p["email"], p["company"].lower(), p["us_phone"]]
    if i == 7: twin[2] = ""                                # same name and company, no email
    if i == 8: twin[0], twin[1] = twin[1], twin[0]         # first and last swapped
    rows.append(twin)
rnd.shuffle(rows)
write_csv(path("05-cleaning", "duplicates-exact-and-near.csv"),
          ["First Name", "Last Name", "Email", "Company", "Phone"], rows)

print("built", OUT)
