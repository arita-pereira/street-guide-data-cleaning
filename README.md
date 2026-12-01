# Street Guide Data Cleaning

![Python](https://img.shields.io/badge/Python-3.10+-blue?style=flat&logo=python&logoColor=white&labelColor=333)
![Dependencies](https://img.shields.io/badge/Dependencies-none%20(stdlib)-2dd4bf?style=flat&labelColor=333)
![Hackathon](https://img.shields.io/badge/Hack%20the%20Map-28%2F11%2F2026-8A2003?style=flat&labelColor=333)
![Estado](https://img.shields.io/badge/Estado-Finalizado-2dd4bf?style=flat&labelColor=333)

The data-cleaning part of a street guide for people experiencing homelessness in Barcelona, built in one day at **Hack the Map**, a solidarity hackathon, for the challenge set by [Arrels Fundació](https://www.arrelsfundacio.org/). This repository holds my scripts, rewired to run on **fictional sample data**, so anyone can run them and see what they do.

![Street Guide Data Cleaning: how the data flows, from the Jotform export through cleaning and review to the JSON for the street guide](assets/data_flow.png)

## 📋 Project Context

Arrels Fundació publishes a printed street guide: where to sleep, eat, shower, keep your things or get help in Barcelona. Behind it, the data lives in an Excel exported from a Jotform form that volunteers fill in when they call each organisation. Our team (RE:Map) built a back office, a web version of the guide and the data pipeline between them.

The export was not ready to publish. Every phone call added a new row, so the same place appeared several times across 2022 to 2026, with its name spelt differently each time. Some answers were in free text where the app needed a yes or no, some fields the form never asked were filled with defaults, and a few free-text fields contained personal email addresses.

**On the real data** (not included here), the cleaning took the export from 145 rows to **85 unique resources with 237 services**, removing 60 outdated duplicates without merging data across years. 49 of them qualified for the public guide.

## ✨ What the cleaning does

`scripts/clean_resources.py` applies these steps in order. Each one comes from a problem found in the real export:

| Step | Problem | What the script does |
|---|---|---|
| 1. Duplicates | The same place submitted several times, names spelt differently | Keeps only the latest submission of each place (no merging across years), uses one canonical name, drops test submissions |
| 2. Social services | Organisations that only *work with* a municipal social service were exported as if they offered one | Flags only SIS, SAIER and CUESB as social services (always shown in the guide); moves the rest to "other" |
| 3. Unknown access | "Rest" services were marked as walk-in although the form never asks | Sets them to `desconocido` (unknown) instead of guessing |
| 3b. Access corrections | Some access types were confirmed later by phone | Applies `data/correcciones_acceso.csv`, each row with date, source and reason |
| 3c. Category corrections | Showers filed under "other" | Applies `data/correcciones_categoria.csv`, matching the service by a fragment of its description |
| 4. Closed places | Places that have closed | Deactivates them, never deletes them |
| 5. Review status | Old or incomplete records looked published | Anything last checked in 2022-2024, without coordinates or inactive becomes `pendiente_revision` |
| 6. Yes/No as text | "No, però caldrà parlar amb un educador/a" lost its nuance when converted to False | Keeps the original answer in a new `*_texto` column when it wasn't exactly "Sí" or "No" |
| 7. Geocoded coordinates | Some coordinates came from geocoding the address | Flags them with `coords_verificar` for a human to check |
| 8. Personal data | Personal emails in free-text fields | Replaces them with `[correo retirado]` and keeps a private log outside the repository |

`scripts/export_guide.py` then turns the cleaned tables into the JSON the web guide reads, applying the business rules: only published, active resources with coordinates, only walk-in services (the focus of the guide), and the social services always included.

## 🛠️ Technical Decisions

- **Dry run by default.** The script prints what it would delete and change; nothing is written without `--aplicar`. On the real data I reviewed the 60 rows to delete before applying.
- **Re-runnable.** Running it twice gives the same files, so it can run again every time the Excel is exported.
- **Only add columns, never rename or delete them.** The back office and the guide already read these tables.
- **No merging across years.** A 2022 opening time mixed with a 2026 address would describe a place that never existed, so each place keeps exactly one submission.
- **Manual corrections as data, not code.** Corrections confirmed with an organisation live in CSV files with date, source and reason, so they are auditable and survive a new export.
- **Stable integer IDs** (`data/guia_ids.csv`), append-only. The guide lets people write down a short code for their saved places, even on paper; reusing a number would send someone to the wrong place.
- **Python standard library only** (`csv`, `json`). Reading and writing an unchanged file gives a byte-identical file, so a diff shows only the real changes.

## 📁 Project Structure

```text
scripts/
  make_sample_data.py   fictional data with the same format and problems as the real export
  clean_resources.py    the cleaning steps (dry run by default)
  export_guide.py       cleaned tables -> JSON for the web guide
data/
  db/                   resources, services and submission history (generated)
  mapeo_duplicados.csv  which submissions belong to the same place, and which is the latest
  correcciones_*.csv    manual corrections, with date, source and reason
output/guia.json        what the web guide reads (generated)
```

## 🚀 Run Locally

Python 3.10 or later, no dependencies to install.

```sh
python3 scripts/make_sample_data.py           # fictional data with the real export's problems
python3 scripts/clean_resources.py            # dry run: shows what would change
python3 scripts/clean_resources.py --aplicar  # apply the cleaning
python3 scripts/clean_resources.py            # run again: nothing left to change
python3 scripts/export_guide.py               # write output/guia.json
```

`make_sample_data.py` resets everything, so you can run the sequence as many times as you like. On the sample, the cleaning goes from 17 rows to 11 places and the guide shows 7 of them.

## 🔒 Data and Privacy

- **All data in this repository is invented**: names, addresses, emails and dates. The social services (SIS, SAIER, CUESB) are real public services, included without contact details.
- The real Excel and the cleaned real data belong to Arrels Fundació and are not published here.
- Personal emails removed by the script are logged in `data/interno/`, which is gitignored.

## 🗺️ Next Steps

- **Structured opening hours.** None of the 143 opening-hours texts in the real data was in a format a program could read ("Dilluns a divendres de 14 a 21 menys dimarts..."), so the guide can't show "open now" yet.
- **Unit tests** for each step, with small fixtures built from the sample generator.
- **Code comments in English.** They are in Spanish because the team worked in Spanish during the hackathon.

## 👩‍💻 Author

**Rita Pereira** ([@arita-pereira](https://github.com/arita-pereira)), part of team **RE:Map** at Hack the Map 2026, with Esra Kesken (database and the Excel converter whose output these scripts read), Erica Bertugli (back office and API) and Carolina Morales (UX/UI design of the street guide).

Challenge by [Arrels Fundació](https://www.arrelsfundacio.org/), organised by Capitole with Python Barcelona.
