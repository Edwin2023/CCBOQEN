# CCBOQEN

CCBOQEN is a lightweight English Codex skill pack for local Excel BQ / BOQ work.

It is designed for a local workstation that already has Codex installed and does not need API keys, OpenClaw, Telegram, scheduled jobs, or any cloud companion configuration.

## Included Skills

| Skill | Purpose |
|---|---|
| `excel-ast` | Understand existing Excel workbooks while preserving formulas, merged cells, number formats, and workbook structure. |
| `xlsx` | Create new Excel workbooks and perform normal spreadsheet editing. |
| `pk-boq` | Standardize, merge, compare, and validate BOQ/BQ files. |
| `translation-agent` | Translate engineering schedules, BOQs, and cost documents with glossary-aware review. |
| `pk-boq-inquiry` | Split BOQs into inquiry packages and extract material inquiry schedules. |
| `pk-boq-quotation` | Compare supplier quotations, classify Q&A, and prepare quotation analysis outputs. |

## Installation

Open PowerShell in this repository and run:

```powershell
.\install.ps1
```

By default, the installer copies the skills to:

```text
%USERPROFILE%\.codex\skills
```

No API token is requested. No OpenClaw, Telegram, Claude, or MCP runtime configuration is installed.

## Usage in Codex

After installation, ask Codex directly, for example:

```text
Use excel-ast to inspect this BQ file first. Preserve formulas, merged cells, number formats, and the original layout. File path: C:\path\to\BQ.xlsx
```

```text
Use pk-boq to standardize this BOQ. Keep the original workbook safe and write the cleaned result to a new file.
```

```text
Use pk-boq-inquiry to split this BOQ into inquiry packages and prepare a material inquiry schedule.
```

```text
Use pk-boq-quotation to compare these supplier quotations against the main BQ and flag missing items, unit mismatches, quantity differences, and abnormal rates.
```

## Security Scope

This repository is intended to be public. It should not contain:

- API keys
- Personal access tokens
- SSH private keys
- Telegram bot tokens
- OpenClaw runtime files
- Private project files
- Local user history or machine state

Run the local scanner before publishing:

```powershell
.\security-scan.ps1
```

## Repository Layout

```text
CCBOQEN/
  install.ps1
  security-scan.ps1
  README.md
  skills/
    excel-ast/
    xlsx/
    pk-boq/
    translation-agent/
    pk-boq-inquiry/
    pk-boq-quotation/
```
