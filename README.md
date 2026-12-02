# Daily Service Report — Partner Report Automation

![Before and after](docs/portada.png)

> Replaces a Power Query + template routine: reads the day's files, applies the business rules and leaves the report and e-mail ready to send.

## Impact

| KPI | Before | After |
|---|---|---|
| Daily time | ~45 min (est.) | **~5 min (−89 %)** |
| Match with previously sent reports | — | **100 % (4 reports, row by row)** |
| Holiday errors in the old template | present | **0 (calculated)** |
| Copy-paste | yes | **0** |
| Record of what was sent | none | **daily archive** |

## What it does
Reads the day's case and payment-plan files, joins them with master data, applies the open / not-open rules with
business-day logic and produces the Excel report, a separate control sheet and the e-mail draft.

## KPIs this unlocks
Daily cases by status · payment-plan uptake · response time to the partner.

## Run it
```bat
instalar.bat          :: creates an isolated virtual environment (first time only)
menu.bat              :: opens the menu
```
Copy `config_ejemplo.py` to `config.py` and point it to your folders.
Tests: `python -m pytest -q`

---

## About this repository
Built by **Andrés Felipe Galvis** (Industrial Engineer · Data Analyst & Automation Lead) for the commercial area of a
regulated public-services company, and published in **sanitized form with the employer's permission**: no company names,
no customer data, no credentials. Every account number, e-mail and figure in the code is synthetic. Code comments and
the console menu are in Spanish (the team's language); a Spanish write-up is in [`docs/README.es.md`](docs/README.es.md).

**Design principles used across all my tools:** drafts, never auto-send · never edit the original files ·
every run leaves an audit trail · doubtful values are flagged for a human, not guessed.

📫 [LinkedIn](https://linkedin.com/in/andresgalvis99) · [All projects](https://github.com/afgalvis29)
