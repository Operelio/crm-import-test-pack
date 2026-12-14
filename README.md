# CRM import test pack: 41 messy CSV and Excel files

These are 41 small CSV and Excel files, each broken the way real contact lists break before they go into a CRM. Every file comes with a note in `expected-results.csv` that says what a correct tool should do with it.

Use the pack to:

- test a CSV or Excel importer, a CRM import, a data-cleaning script or an ETL job
- practice data cleaning on files that behave like the real thing
- check how your own tools handle encodings, Excel damage, duplicates and size limits

Every person and company in it is made up. Email addresses use the reserved `.example` domain. Phone numbers use ranges set aside for fiction: US 555-0100 to 555-0199, UK 020 7946 0xxx and 07700 900xxx, and Australia 0491 570 156.

## What's inside

| Folder | Files | What it covers |
|---|---|---|
| 01-file-format | 18 | Encodings (UTF-8, a byte order mark, Windows-1252, UTF-16), semicolons, quoted line breaks, mixed line endings, blank rows, empty tails, multi-tab and formula workbooks, an old .xls, and truncated, corrupt and renamed files |
| 02-excel-damage | 5 | What opening a CSV in Excel does: phones as 4.4770E+11, lost leading zeros, employee bands turned into dates (1-10 became 1-Oct), dates in three formats, money written seven ways |
| 03-crm-exports | 3 | Files laid out like typical HubSpot, Pipedrive and Salesforce exports, including a formatted report with title rows, subtotals and a footer |
| 04-data-providers | 2 | Two B2B data provider exports covering 25 of the same people, with titles, company names and size bands that disagree |
| 05-cleaning | 5 | Names, countries and emails written every way people write them, exact and near duplicates, blank and duplicate headers |
| 06-matching | 2 | A pair of files to merge or look up by email, where a third of the keys differ in case and spacing |
| 07-size-limits | 6 | 2,000 and 2,001 rows, 1 KB under and over 2 MB, and a 50,000-row file |

The CRM files are laid out the way those exports usually look. They aren't real exports, and the pack isn't connected to HubSpot, Salesforce or Pipedrive.

## How to use expected-results.csv

It has one row per file, with four columns: the folder, the file name, what's wrong with the file, and what a correct tool should do. Some rows give exact counts you can test against. For example:

- `duplicates-exact-and-near.csv` should go from 30 rows to 22 when deduplicated on email.
- Merging the two provider files should give 65 people.
- Matching `pair-b` to `pair-a` by email should find 30, not 20.

## Rebuilding the files

`tools/make_crm_pack.py` builds the files in `02-excel-damage`, `03-crm-exports`, `04-data-providers` and `05-cleaning`, plus the new encoding files in `01-file-format`. It needs Python 3 and openpyxl, and its fixed seed gives the same files every time.

## Where else to find it

- Operelio, with every file listed and described: [operelio.com/research/crm-import-test-pack](https://operelio.com/research/crm-import-test-pack)
- Zenodo, with a DOI: [10.5281/zenodo.25108936](https://doi.org/10.5281/zenodo.25108936)
- Hugging Face: [operelio/crm-import-test-pack](https://huggingface.co/datasets/operelio/crm-import-test-pack)
- GitHub: [Operelio/crm-import-test-pack](https://github.com/Operelio/crm-import-test-pack)

## License and credit

CC BY 4.0. You can use, share and change the files for any purpose, including commercial work, as long as you credit "CRM import test pack by Operelio" with a link to https://operelio.com/research/crm-import-test-pack.

## About

We built this pack to test the free spreadsheet tools at [Operelio](https://operelio.com/tools). The tools clean, split, merge, deduplicate and convert files in the browser, and there's a free extension for Chrome, Edge and Firefox. Operelio is an AI RevOps agent that cleans every lead and list on the way into HubSpot, Salesforce or Pipedrive. These files are the mess it was built to handle.
