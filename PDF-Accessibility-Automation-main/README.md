# PDF Accessibility Automation Suite

End-to-end PDF accessibility remediation and reporting automation for Windows (Python 3.9+).

## What It Does

1. **Download & Batch (`s3_server.py`)** — Downloads `*_tagged.pdf` files from AWS S3 buckets and groups them into 100-file batch sets (`{SERVER}_{DATE}_set_1`, `_set_2`, ...).
2. **PAC 2026 Check (`pac.py`)** — Runs each batch through PAC 2026 (PDF Accessibility Checker) via GUI automation and outputs `PAC_Final_Summary_{label}.xlsx`.
3. **PREP API Check (`prep.py`)** — Runs each batch through the Java Spring Boot `pdfremediation` API and outputs `prep_final_summary_{label}.xlsx`.
4. **Reporting & Notification (`slack.py`)** — Generates 7 Excel comparison reports (including `Final_Accessibility_Report_{label}.xlsx`) and posts a summary to Slack.

## Pipeline Scripts

| Script | Purpose |
|---|---|
| `pipeline.py` | Full end-to-end orchestrator (S3 -> PAC -> PREP -> Slack) |
| `pac_prep_slack.py` | Local pipeline without S3 download |
| `prep_slack.py` | Resume pipeline starting from PREP + Slack |
| `s3_server.py` | S3 downloader and 100-file batcher |
| `pac.py` | PAC 2026 GUI automation |
| `prep.py` | PREP JAR API accessibility checker |
| `slack.py` | Excel report generator and Slack notifier |

## Configuration

Create a `.env` file in the project root with your AWS S3, PREP API, and Slack credentials. See [DOCUMENTATION.md](DOCUMENTATION.md) for the full `.env` structure, folder layout, naming conventions, and usage details.
