# MailX — Owner's Manual

**Intelligent Email Operations** · v1.0.0

MailX watches a mailbox, reacts to special subject lines, downloads and processes attachments, and replies **professionally on the same email thread** — with full logging, organized storage, and an escalation path to humans when something needs review.

This manual covers: how it works, how to run it, how to modify it, and how to build new automations on top of it.

---

## 1. What's in the box

```
MailX/
├── mailx.py                  ← the ENTIRE engine (one file, 10 labeled sections)
├── config.json                 ← ALL settings: triggers, rules, reply wording, folders
├── MailX_All.bat             ← double-click: run both pipelines
├── MailX_PDF.bat             ← double-click: PDF pipeline only
├── MailX_Excel.bat           ← double-click: Excel pipeline only
├── MailX_SelfTest.bat        ← double-click: offline rehearsal using samples/
├── samples/
│   ├── Invoice_INV-2041_Acme.pdf        (clean invoice → success path)
│   ├── Invoice_INV-2042_Globex.pdf      (missing total → schema-mismatch escalation)
│   ├── Scanned_Legacy_Document.pdf      (no readable text → empty-result escalation)
│   └── Sales_Report_JanSep_2025.xlsx    (4,390 rows, deliberately dirty)
└── storage/
    ├── runs/                   ← one timestamped folder per run (logs, eml, attachments, outputs)
    ├── outputs/pdf_json/       ← permanent home for DocuExtract JSON/CSV results
    ├── outputs/excel_cleaned/  ← permanent home for cleaned spreadsheets
    └── index.jsonl             ← master audit log, one JSON line per run
```

**Requirements:** Python 3.10+, `pip install pandas openpyxl pypdf`. Everything else is standard library.

---

## 2. The two showcase pipelines

### Example 1 — "Process PDF MailX"

Any email whose subject **contains** `Process PDF MailX` triggers this flow:

1. MailX downloads **every PDF** attached to the email (any number, each logged separately).
2. Each PDF is handed to **DocuExtract** (config `docuextract.command`), which writes `<name>.txt` containing the JSON result.
3. The JSON is validated against `docuextract.expected_keys`, then saved to `storage/outputs/pdf_json/` as `.json` (plus `.csv` if `also_export_csv` is on).
4. A polished reply goes back **on the same thread**, with a per-document summary: extracted fields, saved-file locations, and a collapsible JSON preview.
5. **Escalation** if a PDF returns nothing, or expected fields are missing: the operations team (config `escalation.recipients`) gets a structured alert, and the sender is told *professionally* that a specialist will follow up — never a raw error dump.

> **DocuExtract not installed yet?** `docuextract.simulation_mode: true` (the default) runs a built-in text fallback so the *entire* pipeline — triggers, downloads, validation, escalation, reply, logging — works end-to-end for demos and the portfolio video. Flip it to `false` when DocuExtract is on the machine.

### Example 2 — "Normalize Excel MailX"

Any email whose subject contains `Normalize Excel MailX` with an `.xlsx` or `.csv` attached triggers:

1. Download → **profile chosen dynamically from the filename** (config `excel.profiles` — a file named anything with "sales" gets the full Sales Report treatment; anything else gets the generic profile).
2. **Normalization:** trim/collapse whitespace, standardize column names, title-case people/places, coerce dates & numbers, remove exact duplicate rows.
3. **Anomaly detection:** log-scale IQR outliers on money/volume columns, negative values, future dates.
4. **Insights:** total revenue, average order value, top products/regions/reps, monthly trend with % change.
5. Reply on the same thread: normalization report + insights + anomaly table, with the **cleaned file attached**.
6. Escalation if the attachment is unreadable or empty after cleaning.

---

## 3. Quick start (5 minutes)

**Rehearse offline (no mailbox needed):**

```
MailX_SelfTest.bat        ← or: python mailx.py --selftest
```

This processes everything in `samples/` through both pipelines. Replies are written as `reply.eml` inside each run folder (open with Outlook/any mail client to see the HTML). Nothing is sent.

**Go live:**

1. Open `config.json` → `mailbox` section:
   - `username` / `password` — for Gmail use an **App Password** (Google Account → Security → 2-Step Verification → App passwords).
   - Set `dry_run: false`.
   - Optionally set `docuextract.simulation_mode: false` and point `docuextract.command` at your DocuExtract install.
2. Run `MailX_All.bat` (or schedule it — see §7).
3. Send yourself an email titled `Process PDF MailX` with PDFs attached, or `Normalize Excel MailX` with the sales report. MailX replies on the same thread.

---

## 4. Filming the 40–50 second portfolio video

Suggested shot list, all reproducible with the included samples:

| Time | Shot |
|------|------|
| 0–8s | Send an email `Process PDF MailX` with the 3 sample PDFs attached (or run SelfTest). |
| 8–20s | Run MailX — console shows per-file log lines: one success, one schema-mismatch escalation, one empty-result escalation. |
| 20–28s | Show the reply email: clean per-document summaries, JSON preview, professional escalation notice. Show `storage/outputs/pdf_json/`. |
| 28–40s | Send `Normalize Excel MailX` with `Sales_Report_JanSep_2025.xlsx` → run → show reply: 87 duplicates removed, 63 anomalies table, top products/regions/reps, trend, cleaned file attached. |
| 40–50s | Flash `storage/runs/` folder structure + `index.jsonl` to show auditability. End card: "MailX — Intelligent Email Operations". |

---

## 5. Configuring MailX (config.json tour)

**You should rarely need to edit code.** The config is the control panel:

| Section | What you control |
|---|---|
| `mailbox` | IMAP/SMTP hosts, credentials, display name, `dry_run` safety switch, how many emails per run, whether processed mail is marked read. |
| `rules` | The two trigger subjects, `contains` vs `exact` matching, allowed attachment extensions per pipeline. |
| `docuextract` | `simulation_mode`, the DocuExtract CLI command template, result extension, output folder, `expected_keys` for schema validation, CSV export on/off, timeout. |
| `excel.normalization` | Every cleaning switch: whitespace, column-name style, dedupe, which columns get title-case / date / number coercion, output date format. |
| `excel.anomaly_detection` | On/off, `method` (`log_iqr` for skewed money data, `iqr` for linear), multiplier, which columns are scanned, negative-value and future-date rules. |
| `excel.profiles` | **Filename → business logic mapping.** First profile whose `match` text appears in the filename wins. Copy the sales profile, change `match` to `"inventory"`, pick different insight types and column names — done. |
| `reply` | Company name, bot signature, greeting style, reply subject prefixes, footer, escalation wording, JSON preview on/off, anomaly table size. |
| `escalation` | On/off, recipients, subject prefix, and four independent triggers (empty PDF, schema mismatch, unreadable file, empty-after-cleaning). |
| `storage` | Run-folder location, master index path, what to keep. |

Every key starting with `_` is a comment — the parser ignores it.

---

## 6. Logging & audit trail

Every run produces a self-contained workspace, e.g. `storage/runs/20261004_153012_pdf/`:

- `run.log` — timestamped, line-by-line narrative of everything MailX did.
- `original.eml` — the incoming email, byte-for-byte.
- `attachments/` — downloaded files, untouched.
- `outputs/` — insights JSON, escalation emails (in dry-run), anything produced.
- `reply.eml` — the exact reply (always saved; also the only copy in dry-run mode).
- `summary.json` — machine-readable record: sender, files, statuses, escalations.

`storage/index.jsonl` accumulates one line per run forever — grep it, load it into pandas, or feed it to a dashboard. Deleting old `runs/` folders is safe; the index remains.

---

## 7. Scheduling & automation

- **Windows Task Scheduler:** create a task running `MailX_All.bat` every N minutes — MailX becomes a hands-free mailroom clerk.
- **Command line for cron/other OS:** `python mailx.py --all`.
- Pipelines are also plain functions: `from mailx import pdf_pipeline, excel_pipeline; pdf_pipeline(load_config())`.

## 8. Building a NEW automation (the pattern)

MailX is one file organized in 10 sections. To add, say, an "Archive Invoice MailX" rule:

1. **Config:** add a trigger subject under `rules`, and any settings your rule needs.
2. **Engine:** write a `my_pipeline(cfg)` function next to the other two in Section 9 — reuse `RunLogger`, `Mailbox`, `iter_attachments`, `ReplyComposer`. Follow the existing shape: *find emails → save attachments → process → event-log each item → compose reply → send → escalate on trouble → finish summary*.
3. **Launcher:** copy a `.bat` file and change the flag; add the flag in Section 10's `main()`.

The composer already gives you professional text+HTML emails with threading headers, so new automations look polished from day one.

## 9. Troubleshooting

| Symptom | Likely cause / fix |
|---|---|
| "Config file not found" | Run from the project folder, or pass `--config path\to\config.json`. |
| IMAP login fails (Gmail) | Use an App Password, not your normal password; IMAP must be enabled in Gmail settings. |
| Nothing is sent | `mailbox.dry_run` is still `true` — replies are in the run folder as `reply.eml`. |
| DocuExtract "no result found" | Check `docuextract.command` and that DocuExtract writes `<name>.txt` next to the PDF; raise `timeout_seconds` for big files. |
| Excel "unreadable" escalation | Password-protected or legacy `.xls` — convert to `.xlsx`/`.csv` (or extend `ExcelEngine.load`). |
| Want a dry rehearsal before a client demo | `MailX_SelfTest.bat` — identical pipeline, zero risk. |

---

*MailX — Intelligent Email Operations. Config first, code second; every email answered, every run logged.*
