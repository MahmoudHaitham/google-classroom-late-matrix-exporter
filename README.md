# Google Classroom Late Matrix Exporter

<p align="center">
  <img src="docs/screenshots/01-terminal-session.png" alt="Late matrix exporter session" width="920"/>
</p>

<p align="center">
  <strong>Export a Classroom course to an Excel late-status matrix with human-readable lateness durations, red empty-hand-in cells, and API retry resilience.</strong>
</p>

---

## Overview

Alternative matrix exporter focused on **Classroom due datetime** (not posting grace). Cell values:

| Value | Meaning |
|-------|---------|
| **Done** | On or before due |
| **Missing** | Never turned in |
| **Late by N days, M hours, K minutes** | Precise lateness from due → turn-in |
| **Red fill** | Turned in (Done/Late) but **no attachment** |

Includes **exponential backoff** on HTTP 429/5xx and pauses between assignments to respect quotas.

---

## Architecture

```mermaid
flowchart TB
    A[OAuth + course pick] --> B[Paginated API with retry]
    B --> C[Per assignment due datetime]
    C --> D[turn_in vs due comparison]
    D --> E[format_late_duration]
    E --> F[Matrix + AssignmentMeta xlsx]
    D --> G[Red if no attachment]
```

### Retry policy

```python
_RETRYABLE_HTTP = {429, 500, 502, 503, 504}
_MAX_RETRIES = 8
_INITIAL_BACKOFF_SEC = 2.0
_MAX_BACKOFF_SEC = 60.0
```

---

## Installation

```bash
git clone https://github.com/MahmoudHaitham/google-classroom-late-matrix-exporter.git
cd google-classroom-late-matrix-exporter
python -m pip install -r requirements.txt
```


### Google Cloud setup

1. Create a project in [Google Cloud Console](https://console.cloud.google.com/).
2. Enable **Google Classroom API** (and **Google Drive API** / **Google Sheets API** where noted).
3. Create **OAuth 2.0 Client ID** (Desktop app) → download JSON → save as `credentials.json`.
4. First run opens a browser for consent; tokens are cached locally (`token.json` or `token_download.json`).

> **Never commit** `credentials.json` or `token*.json`. A `credentials.json.example` template is included.

---

## Usage

```bash
python late_matrix_exporter.py
```

Output: `<course_name>_ramzy.xlsx` with sheets **Matrix** and **AssignmentMeta**.

---

## Comparison with assignment-matrix exporter

| Aspect | assignment-matrix | late-matrix-exporter |
|--------|-------------------|----------------------|
| Lateness basis | Posting grace (8 days) | Classroom due date |
| Late format | `Late N days` | `Late by N days, M hours, K minutes` |
| API retries | Basic pagination | Exponential backoff |
| Quizzes | Included | Included |

---

## License

Internal academic tooling.
