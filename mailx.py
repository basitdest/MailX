#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
 MailX — Intelligent Email Operations
================================================================================
 A single-file engine that watches a mailbox, triggers on special subject
 lines, downloads attachments, processes them, and replies professionally
 on the same thread.

 Two showcase pipelines are built in (both fully config-driven):

   EXAMPLE 1 — "Process PDF MailX"
       email in -> PDF attachments downloaded -> DocuExtract converts each
       PDF to structured JSON (saved to a fixed folder) -> a professional,
       human-readable reply is sent back on the same thread. Missing fields
       or empty extractions trigger an escalation to the operations team.
       Multiple PDFs in one email are handled individually, each with its
       own log entry.

   EXAMPLE 2 — "Normalize Excel MailX"
       email in -> .xlsx/.csv attachment downloaded -> normalisation
       (trim spaces, drop duplicates, standardise columns/dates/numbers)
       -> anomaly detection -> business insights picked dynamically from
       the FILENAME (see config: excel.profiles) -> cleaned file + insight
       summary replied on the same thread.

 Everything routine (subjects, folders, reply wording, thresholds,
 escalation addresses, business rules) lives in config.json — edit that
 file, not this one. See the Owner's Manual for guidance.

 Usage:
   python mailx.py --all                 process both trigger subjects
   python mailx.py --pdf                 only the PDF pipeline
   python mailx.py --excel               only the Excel pipeline
   python mailx.py --selftest            run both pipelines offline
                                           against the files in samples/
   python mailx.py --config myconf.json  use another config file

 Windows launchers are provided: MailX_All.bat / MailX_PDF.bat /
 MailX_Excel.bat / MailX_SelfTest.bat
================================================================================
"""

# ---------------------------------------------------------------------------
# SECTION 0 — Imports & constants
# ---------------------------------------------------------------------------
import argparse
import csv
import imaplib
import json
import logging
import os
import re
import shutil
import smtplib
import subprocess
import sys
import traceback
from datetime import datetime
from email import message_from_bytes
from email.header import decode_header, make_header
from email.message import EmailMessage
from email.utils import parseaddr, getaddresses
from html import escape
from pathlib import Path

import numpy as np
import pandas as pd

VERSION = "1.0.0"
BASE_DIR = Path(__file__).resolve().parent          # project root (this file's folder)


# ---------------------------------------------------------------------------
# SECTION 1 — Configuration
# ---------------------------------------------------------------------------
def load_config(path: str | None = None) -> dict:
    """Load config.json. Keys starting with '_' are comments and ignored."""
    cfg_path = Path(path) if path else BASE_DIR / "config.json"
    if not cfg_path.is_absolute():
        cfg_path = BASE_DIR / cfg_path
    if not cfg_path.exists():
        raise FileNotFoundError(f"Config file not found: {cfg_path}")
    with open(cfg_path, "r", encoding="utf-8") as fh:
        cfg = json.load(fh)
    cfg["_config_path"] = str(cfg_path)
    return cfg


def resolve_path(p: str) -> Path:
    """Resolve a config path relative to the project root."""
    path = Path(p)
    return path if path.is_absolute() else BASE_DIR / path


# ---------------------------------------------------------------------------
# SECTION 2 — Run workspace & logging
# ---------------------------------------------------------------------------
class RunLogger:
    """
    One RunLogger = one processing run. It creates a timestamped folder:

        storage/runs/20261004_153012_pdf/
            run.log               full human-readable log
            original.eml          copy of the incoming email (if enabled)
            attachments/          downloaded attachments, untouched
            outputs/              everything produced for THIS email
            reply.eml             the reply (when dry_run is on)
            summary.json          machine-readable record of the run

    and appends one line to storage/index.jsonl (the master index) so you
    can audit every email MailX has ever handled.
    """

    def __init__(self, cfg: dict, pipeline: str, tag: str = ""):
        self.cfg = cfg
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        folder = resolve_path(cfg["storage"]["runs_folder"]) / f"{stamp}_{pipeline}{('_' + tag) if tag else ''}"
        # make unique if two runs start in the same second
        n = 1
        base = folder
        while folder.exists():
            n += 1
            folder = Path(f"{base}_{n}")
        (folder / "attachments").mkdir(parents=True, exist_ok=True)
        (folder / "outputs").mkdir(parents=True, exist_ok=True)
        self.folder = folder

        self.log = logging.getLogger(f"mailx.{stamp}.{pipeline}.{n}")
        self.log.setLevel(logging.DEBUG)
        self.log.propagate = False
        fmt = logging.Formatter("%(asctime)s  %(levelname)-7s  %(message)s", "%H:%M:%S")
        fh = logging.FileHandler(folder / "run.log", encoding="utf-8")
        fh.setFormatter(fmt)
        self.log.addHandler(fh)
        ch = logging.StreamHandler(sys.stdout)
        ch.setFormatter(fmt)
        ch.setLevel(logging.INFO)
        self.log.addHandler(ch)
        self.events: list[dict] = []   # per-item log lines (one per attachment, etc.)

    # -- convenience wrappers -------------------------------------------------
    def info(self, msg):  self.log.info(msg)
    def warn(self, msg):  self.log.warning(msg)
    def error(self, msg): self.log.error(msg)

    def event(self, item: str, status: str, detail: str):
        """Structured per-item entry, echoed to run.log and summary.json."""
        self.events.append({"item": item, "status": status, "detail": detail,
                            "time": datetime.now().isoformat(timespec="seconds")})
        self.info(f"[{status.upper():9s}] {item} — {detail}")

    def save_email_copy(self, raw_bytes: bytes):
        if self.cfg["storage"].get("keep_email_copy", True):
            (self.folder / "original.eml").write_bytes(raw_bytes)

    def save_attachment(self, filename: str, data: bytes) -> Path:
        dest = self.folder / "attachments" / safe_filename(filename)
        dest.write_bytes(data)
        self.info(f"Saved attachment -> {dest}")
        return dest

    def save_output(self, filename: str, data: bytes | str) -> Path:
        dest = self.folder / "outputs" / safe_filename(filename)
        dest.write_bytes(data.encode("utf-8") if isinstance(data, str) else data)
        self.info(f"Saved output -> {dest}")
        return dest

    def save_reply_eml(self, msg: EmailMessage):
        (self.folder / "reply.eml").write_bytes(bytes(msg))
        self.info(f"Reply saved -> {self.folder / 'reply.eml'}")

    def finish(self, summary: dict):
        summary = {"run_folder": str(self.folder),
                   "finished_at": datetime.now().isoformat(timespec="seconds"),
                   "events": self.events, **summary}
        (self.folder / "summary.json").write_text(
            json.dumps(summary, indent=2, ensure_ascii=False, default=str), encoding="utf-8")
        idx = resolve_path(self.cfg["storage"]["master_index"])
        idx.parent.mkdir(parents=True, exist_ok=True)
        with open(idx, "a", encoding="utf-8") as fh:
            fh.write(json.dumps(summary, ensure_ascii=False, default=str) + "\n")
        self.info(f"Run complete. Workspace: {self.folder}")
        return summary


def safe_filename(name: str) -> str:
    """Strip path components and dangerous characters from an attachment name."""
    name = os.path.basename(name).strip().replace(" ", "_")
    return re.sub(r"[^A-Za-z0-9._-]", "", name) or "unnamed"


# ---------------------------------------------------------------------------
# SECTION 3 — Mailbox client (IMAP fetch / SMTP reply / dry-run)
# ---------------------------------------------------------------------------
class Mailbox:
    """
    Thin wrapper around IMAP (read) + SMTP (send).
    When config.mailbox.dry_run is true, nothing is sent: replies are written
    as reply.eml inside the run folder instead — perfect for demos and tests.
    """

    def __init__(self, cfg: dict, logger: RunLogger):
        self.cfg = cfg
        self.mcfg = cfg["mailbox"]
        self.log = logger

    # -- reading --------------------------------------------------------------
    def fetch_triggered_messages(self, trigger_subject: str) -> list[dict]:
        """Return [{uid, raw, msg}] for unseen (or all) emails whose subject
        matches the trigger, newest limited by max_emails_per_run."""
        m = self.mcfg
        conn = imaplib.IMAP4_SSL(m["imap_host"], int(m["imap_port"]))
        try:
            conn.login(m["username"], m["password"])
            conn.select(m.get("search_folder", "INBOX"))
            flag = "UNSEEN" if m.get("only_unseen", True) else "ALL"
            # SUBJECT search is ASCII-only on many servers; fall back to scan.
            typ, data = conn.search(None, flag)
            if typ != "OK":
                self.log.warn("IMAP search failed; no messages processed.")
                return []
            ids = data[0].split()[-int(m.get("max_emails_per_run", 10)):]
            out = []
            match_mode = self.cfg["rules"].get("subject_match", "contains")
            for num in ids:
                typ, msg_data = conn.fetch(num, "(RFC822)")
                if typ != "OK" or not msg_data or not msg_data[0]:
                    continue
                raw = msg_data[0][1]
                msg = message_from_bytes(raw)
                subj = decode_str(msg.get("Subject", ""))
                hit = (subj.strip().lower() == trigger_subject.strip().lower()
                       if match_mode == "exact"
                       else trigger_subject.strip().lower() in subj.lower())
                if hit:
                    out.append({"uid": num.decode(), "raw": raw, "msg": msg})
                    if m.get("mark_seen_after_processing", False) is False:
                        conn.store(num, "-FLAGS", "\\Seen")  # keep unread
            return out
        finally:
            try:
                conn.logout()
            except Exception:
                pass

    # -- sending ---------------------------------------------------------------
    def send_reply(self, original, to_addr: str, subject: str,
                   text_body: str, html_body: str,
                   attachments: list[Path] | None = None) -> EmailMessage:
        """Build (and, unless dry_run, send) a threaded reply."""
        m = self.mcfg
        reply = EmailMessage()
        reply["From"] = f'{m.get("from_name", "MailX")} <{m["username"]}>'
        reply["To"] = to_addr
        reply["Subject"] = subject
        reply["Date"] = datetime.now().strftime("%a, %d %b %Y %H:%M:%S %z")
        # threading headers so it lands in the same conversation
        if original is not None:
            mid = original.get("Message-ID")
            if mid:
                reply["In-Reply-To"] = mid
                reply["References"] = mid
        reply.set_content(text_body)
        reply.add_alternative(html_body, subtype="html")
        for path in attachments or []:
            path = Path(path)
            mime = ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet") \
                if path.suffix.lower() == ".xlsx" else ("application", "octet-stream")
            reply.add_attachment(path.read_bytes(), maintype=mime[0],
                                 subtype=mime[1], filename=path.name)

        if m.get("dry_run", True):
            self.log.warn("dry_run=true -> reply NOT sent; saved to run folder instead.")
        else:
            with smtplib.SMTP(m["smtp_host"], int(m["smtp_port"])) as smtp:
                smtp.starttls()
                smtp.login(m["username"], m["password"])
                smtp.send_message(reply)
            self.log.info(f"Reply sent to {to_addr} :: {subject}")
        return reply

    def send_escalation(self, reason: str, context: dict):
        """Notify the operations team (see config.escalation)."""
        esc = self.cfg["escalation"]
        if not esc.get("enabled", True):
            return
        subject = f'{esc.get("subject_prefix", "[MailX ESCALATION]")} {reason}'
        lines = [f"Reason : {reason}", "",
                 "Context:", json.dumps(context, indent=2, default=str), "",
                 f"Run folder: {self.log.folder}",
                 f"Time      : {datetime.now().isoformat(timespec='seconds')}"]
        msg = EmailMessage()
        msg["From"] = f'{self.mcfg.get("from_name", "MailX")} <{self.mcfg["username"]}>'
        msg["To"] = ", ".join(esc.get("recipients", []))
        msg["Subject"] = subject
        msg.set_content("\n".join(lines))
        if self.mcfg.get("dry_run", True):
            self.log.save_output("escalation.eml", bytes(msg))
            self.log.warn(f"ESCALATION (dry-run, saved): {reason}")
        else:
            with smtplib.SMTP(self.mcfg["smtp_host"], int(self.mcfg["smtp_port"])) as smtp:
                smtp.starttls()
                smtp.login(self.mcfg["username"], self.mcfg["password"])
                smtp.send_message(msg)
            self.log.warn(f"ESCALATION sent to {msg['To']}: {reason}")
        self.log.event("escalation", "escalated", reason)


# ---------------------------------------------------------------------------
# SECTION 4 — Message helpers (subjects, senders, attachments, fake emails)
# ---------------------------------------------------------------------------
def decode_str(value: str) -> str:
    """Decode RFC-2047 headers (subjects, names) to plain unicode."""
    try:
        return str(make_header(decode_header(value or "")))
    except Exception:
        return value or ""


def sender_of(msg) -> tuple[str, str]:
    """Return (display_name, address) of the sender."""
    name, addr = parseaddr(msg.get("From", "")) if msg is not None else ("Demo User", "demo@example.com")
    return (decode_str(name) or addr.split("@")[0].replace(".", " ").title(), addr)


def iter_attachments(msg, allowed_exts: list[str]):
    """Yield (filename, bytes) for attachments whose extension is allowed."""
    for part in msg.walk():
        if part.get_content_maintype() == "multipart":
            continue
        filename = part.get_filename()
        if not filename:
            continue
        filename = decode_str(filename)
        if Path(filename).suffix.lower() in [e.lower() for e in allowed_exts]:
            payload = part.get_payload(decode=True)
            if payload:
                yield filename, payload


def build_fake_message(sender: str, subject: str, attachment_paths: list[Path],
                       body: str = "") -> tuple[bytes, EmailMessage]:
    """Build an in-memory email — used by --selftest so the whole pipeline can
    be rehearsed without a live mailbox."""
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = "mailx@demo.local"
    msg["Subject"] = subject
    msg["Message-ID"] = f"<selftest-{datetime.now().timestamp()}@demo.local>"
    msg.set_content(body or "Please process the attached file(s). Thanks!")
    for p in attachment_paths:
        p = Path(p)
        mime = ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet") \
            if p.suffix.lower() == ".xlsx" else ("application", "octet-stream")
        msg.add_attachment(p.read_bytes(), maintype=mime[0], subtype=mime[1], filename=p.name)
    return bytes(msg), msg


# ---------------------------------------------------------------------------
# SECTION 5 — DocuExtract adapter  (EXAMPLE 1 core)
# ---------------------------------------------------------------------------
class DocuExtractClient:
    """
    Hands a PDF to DocuExtract and collects the structured result.

    Production mode (simulation_mode = false):
        runs  config.docuextract.command   e.g.  "docuextract {pdf_path}"
        DocuExtract writes  <same-name>.txt  containing the JSON result,
        which MailX then reads, validates and stores.

    Simulation mode (simulation_mode = true):
        a built-in lightweight text fallback (pypdf) extracts raw text and
        pulls common invoice fields with regex, so the complete pipeline —
        download -> extract -> validate -> escalate -> reply — can be
        demonstrated before DocuExtract is wired in.
    """

    def __init__(self, cfg: dict, logger: RunLogger):
        self.dcfg = cfg["docuextract"]
        self.log = logger

    def extract(self, pdf_path: Path) -> dict:
        """Return {'status', 'data', 'json_path', 'csv_path', 'missing_keys', 'error'}."""
        result = {"status": "ok", "data": None, "json_path": None, "csv_path": None,
                  "missing_keys": [], "error": None}
        try:
            if self.dcfg.get("simulation_mode", False):
                data = self._simulate(pdf_path)
            else:
                data = self._run_docuextract(pdf_path)
        except Exception as exc:
            result.update(status="error", error=f"{type(exc).__name__}: {exc}")
            return result

        if not data:
            result["status"] = "empty"
            return result

        result["data"] = data
        # ---- validation against expected keys (config-driven) ---------------
        expected = self.dcfg.get("expected_keys", [])
        if expected:
            flat = self._flatten_keys(data)
            result["missing_keys"] = [k for k in expected if k not in flat]
            if result["missing_keys"]:
                result["status"] = "schema_mismatch"

        # ---- persist JSON (and optional CSV) --------------------------------
        out_dir = resolve_path(self.dcfg.get("result_folder", "storage/outputs/pdf_json"))
        out_dir.mkdir(parents=True, exist_ok=True)
        json_path = out_dir / f"{pdf_path.stem}.json"
        json_path.write_text(json.dumps(data, indent=2, ensure_ascii=False, default=str),
                             encoding="utf-8")
        result["json_path"] = str(json_path)
        if self.dcfg.get("also_export_csv", True):
            result["csv_path"] = str(self._to_csv(data, out_dir / f"{pdf_path.stem}.csv"))
        return result

    # -- production path -------------------------------------------------------
    def _run_docuextract(self, pdf_path: Path) -> dict | None:
        cmd = self.dcfg["command"].format(pdf_path=str(pdf_path))
        self.log.info(f"Calling DocuExtract: {cmd}")
        proc = subprocess.run(cmd, shell=True, capture_output=True, text=True,
                              timeout=int(self.dcfg.get("timeout_seconds", 120)),
                              cwd=str(pdf_path.parent))
        if proc.returncode != 0:
            raise RuntimeError(f"DocuExtract exited {proc.returncode}: {proc.stderr.strip()}")
        # DocuExtract writes <same-name>.txt next to the PDF (or in cwd)
        candidates = [pdf_path.with_suffix(self.dcfg.get("result_extension", ".txt")),
                      Path(str(pdf_path) + self.dcfg.get("result_extension", ".txt"))]
        txt_path = next((c for c in candidates if c.exists()), None)
        if txt_path is None:
            raise FileNotFoundError(
                f"DocuExtract finished but no {self.dcfg.get('result_extension')} "
                f"result found next to {pdf_path.name}")
        return self._parse_result_text(txt_path.read_text(encoding="utf-8", errors="replace"))

    # -- simulation path -------------------------------------------------------
    def _simulate(self, pdf_path: Path) -> dict | None:
        """Lightweight stand-in so demos work without DocuExtract installed."""
        self.log.warn("DocuExtract SIMULATION mode (set simulation_mode=false in production)")
        try:
            from pypdf import PdfReader
        except ImportError:
            raise RuntimeError("simulation mode needs pypdf: pip install pypdf")
        reader = PdfReader(str(pdf_path))
        text = "\n".join((page.extract_text() or "") for page in reader.pages).strip()
        if not text:
            return None  # nothing readable -> triggers empty-result escalation
        return self._parse_result_text(text, source_pdf=pdf_path.name)

    # -- shared result parsing -------------------------------------------------
    def _parse_result_text(self, text: str, source_pdf: str = "") -> dict | None:
        """Accept raw JSON (what DocuExtract produces) or fall back to pulling
        common document fields out of plain text."""
        text = text.strip()
        if not text:
            return None
        # 1) DocuExtract native output: the .txt already holds JSON
        try:
            data = json.loads(text)
            if isinstance(data, dict):
                data.setdefault("_source_file", source_pdf)
                return data
            return {"records": data, "_source_file": source_pdf}
        except json.JSONDecodeError:
            pass
        # 2) plain-text fallback: grab well-known invoice-style fields
        def grab(patterns):
            for pat in patterns:
                m = re.search(pat, text, re.IGNORECASE)
                if m:
                    return m.group(1).strip()
            return None

        data = {
            "invoice_number": grab([r"\b(INV[-/]?\d[\w\-\/]*)",
                                    r"invoice\s*(?:no\.?|number|#)\s*[:#]?\s*([A-Z0-9][A-Z0-9\-\/]+)"]),
            "invoice_date": grab([r"(?:invoice\s*)?date\s*[:]?\s*([A-Za-z0-9, \-/]{6,20})",
                                  r"\b(\d{4}-\d{2}-\d{2})\b", r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b"]),
            "billed_to": grab([r"bill(?:ed)?\s*to\s*[:]?\s*(.+)", r"customer\s*[:]?\s*(.+)"]),
            "total_amount": grab([r"total\s*(?:amount|due)?\s*[:]?\s*\$?\s*([\d,]+\.\d{2})",
                                  r"amount\s*due\s*[:]?\s*\$?\s*([\d,]+\.\d{2})"]),
            "currency": "USD" if "$" in text else None,
            "_extraction": "simulation-fallback",
            "_source_file": source_pdf,
            "_raw_text_preview": text[:400],
        }
        return {k: v for k, v in data.items() if v is not None} or None

    @staticmethod
    def _flatten_keys(data, prefix="") -> set:
        keys = set()
        if isinstance(data, dict):
            for k, v in data.items():
                keys.add(f"{prefix}{k}")
                keys |= DocuExtractClient._flatten_keys(v, f"{prefix}{k}.")
        elif isinstance(data, list) and data:
            keys |= DocuExtractClient._flatten_keys(data[0], prefix)
        return keys

    @staticmethod
    def _to_csv(data, csv_path: Path) -> Path:
        """Flatten the JSON into a two-column CSV (key, value)."""
        rows = []

        def walk(obj, prefix=""):
            if isinstance(obj, dict):
                for k, v in obj.items():
                    walk(v, f"{prefix}{k}.")
            elif isinstance(obj, list):
                for i, v in enumerate(obj):
                    walk(v, f"{prefix}[{i}].")
            else:
                rows.append((prefix.rstrip("."), obj))

        walk(data)
        with open(csv_path, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["field", "value"])
            w.writerows(rows)
        return csv_path


# ---------------------------------------------------------------------------
# SECTION 6 — Excel engine  (EXAMPLE 2 core)
# ---------------------------------------------------------------------------
class ExcelEngine:
    """
    Loads .xlsx/.csv, normalises it, detects anomalies and computes business
    insights. WHICH insights are computed is decided dynamically from the
    attachment FILENAME via config.excel.profiles — e.g. any file whose name
    contains "sales" gets the full Sales Report treatment; anything else
    falls back to the generic profile (match: "").
    """

    def __init__(self, cfg: dict, logger: RunLogger):
        self.ecfg = cfg["excel"]
        self.log = logger

    # -- profile selection ------------------------------------------------------
    def resolve_profile(self, filename: str) -> dict:
        for prof in self.ecfg.get("profiles", []):
            if prof.get("match", "") and prof["match"].lower() in filename.lower():
                self.log.info(f"Filename '{filename}' matched profile '{prof['label']}'")
                return prof
        generic = next((p for p in self.ecfg.get("profiles", []) if not p.get("match")), {})
        self.log.info(f"Filename '{filename}' -> generic profile")
        return generic

    # -- loading -----------------------------------------------------------------
    def load(self, path: Path) -> pd.DataFrame:
        if path.suffix.lower() == ".csv":
            return pd.read_csv(path, dtype=str)
        return pd.read_excel(path, dtype=str, engine="openpyxl")

    # -- normalisation ------------------------------------------------------------
    def normalize(self, df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
        n = self.ecfg.get("normalization", {})
        report = {"rows_before": len(df)}

        if n.get("standardize_column_names", True):
            df.columns = [re.sub(r"[^a-z0-9]+", "_", str(c).strip().lower()).strip("_")
                          for c in df.columns]

        if n.get("trim_whitespace", True):
            df = df.map(lambda v: v.strip() if isinstance(v, str) else v)
        if n.get("collapse_internal_spaces", True):
            df = df.map(lambda v: re.sub(r"\s+", " ", v) if isinstance(v, str) else v)
        report["whitespace_cleaned"] = True

        for col in n.get("title_case_text_columns", []):
            if col in df.columns:
                df[col] = df[col].map(lambda v: v.title() if isinstance(v, str) else v)

        for col in n.get("coerce_dates", []):
            if col in df.columns:
                parsed = pd.to_datetime(df[col], errors="coerce", format="mixed", dayfirst=False)
                df[col] = parsed.dt.strftime(n.get("date_output_format", "%Y-%m-%d"))
        for col in n.get("coerce_numbers", []):
            if col in df.columns:
                df[col] = pd.to_numeric(
                    df[col].astype(str).str.replace(r"[$,]", "", regex=True), errors="coerce")

        if n.get("remove_duplicate_rows", True):
            before = len(df)
            df = df.drop_duplicates().reset_index(drop=True)
            report["duplicates_removed"] = before - len(df)
        report["rows_after"] = len(df)
        return df, report

    # -- anomaly detection ---------------------------------------------------------
    def detect_anomalies(self, df: pd.DataFrame) -> list[dict]:
        a = self.ecfg.get("anomaly_detection", {})
        if not a.get("enabled", True):
            return []
        findings = []
        mult = float(a.get("iqr_multiplier", 2.0))
        method = a.get("method", "log_iqr")   # 'log_iqr' (robust for skewed money data) or 'iqr'

        for col in a.get("numeric_columns", []):
            if col not in df.columns or not pd.api.types.is_numeric_dtype(df[col]):
                continue
            series = df[col].dropna()
            if series.empty:
                continue
            positive = series[series > 0]
            if method == "log_iqr" and len(positive) >= 20:
                work = np.log10(positive)          # money/volume data is skewed; log tames it
                scale = "log10"
            else:
                work = series
                scale = "linear"
            q1, q3 = work.quantile(0.25), work.quantile(0.75)
            iqr = q3 - q1
            lo, hi = q1 - mult * iqr, q3 + mult * iqr
            if scale == "log10":
                lo_v, hi_v = 10 ** lo, 10 ** hi
                mask = (df[col] > hi_v) | ((df[col] < lo_v) & (df[col] > 0))
            else:
                lo_v, hi_v = lo, hi
                mask = (df[col] < lo_v) | (df[col] > hi_v)
            for idx in df.index[mask.fillna(False)]:
                findings.append({"row": int(idx) + 2, "column": col,
                                 "value": df.at[idx, col],
                                 "reason": f"statistical outlier vs. normal range "
                                           f"[{lo_v:,.2f} … {hi_v:,.2f}]"})

        for col in a.get("flag_negative_in", []):
            if col in df.columns and pd.api.types.is_numeric_dtype(df[col]):
                for idx in df.index[(df[col] < 0).fillna(False)]:
                    findings.append({"row": int(idx) + 2, "column": col,
                                     "value": df.at[idx, col], "reason": "negative value"})

        for col in a.get("flag_future_dates_in", []):
            if col in df.columns:
                dates = pd.to_datetime(df[col], errors="coerce")
                for idx in df.index[dates > pd.Timestamp.now()]:
                    findings.append({"row": int(idx) + 2, "column": col,
                                     "value": df.at[idx, col], "reason": "date is in the future"})
        self.log.info(f"Anomaly scan complete: {len(findings)} finding(s)")
        return findings

    # -- insights -------------------------------------------------------------------
    def compute_insights(self, df: pd.DataFrame, profile: dict) -> dict:
        wanted = profile.get("insights", ["totals"])
        top_n = int(profile.get("top_n", 5))
        ins: dict = {"profile": profile.get("label", "Generic Dataset")}

        if "totals" in wanted:
            ins["row_count"] = int(len(df))
            ins["column_count"] = int(len(df.columns))
            rev_col = profile.get("revenue_column")
            if rev_col and rev_col in df.columns and pd.api.types.is_numeric_dtype(df[rev_col]):
                ins["total_revenue"] = round(float(df[rev_col].sum()), 2)
                ins["currency"] = "USD"

        def top_by(group_col, value_col):
            if group_col in df.columns and value_col in df.columns:
                s = df.groupby(df[group_col])[value_col].sum().sort_values(ascending=False)
                return [{"name": str(k), "value": round(float(v), 2)} for k, v in s.head(top_n).items()]
            return []

        if "top_products" in wanted:
            ins["top_products"] = top_by(profile.get("product_column", ""),
                                         profile.get("revenue_column", ""))
        if "top_regions" in wanted:
            ins["top_regions"] = top_by(profile.get("region_column", ""),
                                        profile.get("revenue_column", ""))
        if "top_reps" in wanted:
            ins["top_reps"] = top_by(profile.get("rep_column", ""),
                                     profile.get("revenue_column", ""))

        if "monthly_trend" in wanted:
            dcol, rcol = profile.get("date_column", ""), profile.get("revenue_column", "")
            if dcol in df.columns and rcol in df.columns:
                dates = pd.to_datetime(df[dcol], errors="coerce")
                # ignore unparseable and future-dated rows (those are reported as anomalies)
                valid = dates.notna() & (dates <= pd.Timestamp.now())
                tmp = df[valid].assign(_m=dates[valid].dt.to_period("M").astype(str))
                trend = tmp.groupby("_m")[rcol].sum().dropna()
                ins["monthly_trend"] = [{"month": str(k), "value": round(float(v), 2)}
                                        for k, v in trend.items() if k != "NaT"]
                if len(trend) >= 2:
                    first, last = trend.iloc[0], trend.iloc[-1]
                    if first:
                        ins["trend_change_pct"] = round(float((last - first) / first * 100), 1)

        if "avg_order_value" in wanted:
            rcol = profile.get("revenue_column", "")
            if rcol in df.columns and pd.api.types.is_numeric_dtype(df[rcol]) and len(df):
                ins["avg_order_value"] = round(float(df[rcol].mean()), 2)

        if "column_profile" in wanted:
            ins["column_profile"] = [{"column": c,
                                      "non_empty": int(df[c].notna().sum()),
                                      "unique": int(df[c].nunique())} for c in df.columns]
        return ins

    def save_cleaned(self, df: pd.DataFrame, source_name: str) -> Path:
        out_dir = resolve_path(self.ecfg.get("cleaned_output_folder", "storage/outputs/excel_cleaned"))
        out_dir.mkdir(parents=True, exist_ok=True)
        out = out_dir / f"{Path(source_name).stem}_CLEANED.xlsx"
        df.to_excel(out, index=False, engine="openpyxl")
        return out


# ---------------------------------------------------------------------------
# SECTION 7 — Reply composer  (professional, template-driven emails)
# ---------------------------------------------------------------------------
class ReplyComposer:
    """
    Turns raw results into polished business emails (plain text + HTML).
    Wording, greeting, subjects, signature and footer all come from
    config.reply — change the tone of every email MailX sends without
    touching code.
    """

    def __init__(self, cfg: dict):
        self.r = cfg["reply"]

    def _greeting(self, sender_name: str) -> str:
        return self.r.get("greeting_style", "Hi {sender_name},").format(sender_name=sender_name)

    def _footer_text(self) -> str:
        return f"\n{self.r.get('footer_note', '')}\n\nBest regards,\n{self.r.get('bot_signature', 'MailX')}\n{self.r.get('company_name', '')}"

    def _footer_html(self) -> str:
        return (f"<hr><p style='color:#888;font-size:12px'>{escape(self.r.get('footer_note',''))}</p>"
                f"<p>Best regards,<br><b>{escape(self.r.get('bot_signature','MailX'))}</b><br>"
                f"{escape(self.r.get('company_name',''))}</p>")

    # ---------- EXAMPLE 1: PDF reply ------------------------------------------
    def pdf_reply(self, sender_name: str, results: list[dict],
                  escalated: bool) -> tuple[str, str, str]:
        """results = one dict per PDF: {file, status, data, json_path, csv_path, missing_keys, error}"""
        ok = [r for r in results if r["status"] == "ok"]
        subject = (f'{self.r.get("pdf_subject_prefix", "Re: Processed")} — '
                   f"{len(ok)}/{len(results)} document(s) extracted")

        text = [self._greeting(sender_name), "",
                f"Thank you — MailX has processed {len(results)} PDF attachment(s) from your email. "
                f"Here is the summary per document:", ""]
        html = [f"<p>{escape(self._greeting(sender_name))}</p>",
                f"<p>Thank you — <b>MailX</b> has processed <b>{len(results)}</b> PDF attachment(s) "
                f"from your email. Per-document summary below.</p>"]

        for i, r in enumerate(results, 1):
            text.append(f"--- Document {i}: {r['file']} ---")
            html.append(f"<h3 style='margin-bottom:4px'>📄 Document {i}: {escape(r['file'])}</h3>")
            if r["status"] == "ok":
                data = r.get("data") or {}
                preview = self._kv_preview(data)
                text.append("Status: extracted successfully")
                text.append(f"Saved JSON: {r.get('json_path')}")
                if r.get("csv_path"):
                    text.append(f"Saved CSV : {r.get('csv_path')}")
                for k, v in preview:
                    text.append(f"  • {k}: {v}")
                html.append("<p>Status: <b style='color:green'>Extracted successfully</b></p><ul>")
                for k, v in preview:
                    html.append(f"<li><b>{escape(k)}</b>: {escape(str(v))}</li>")
                html.append("</ul>")
                if self.r.get("include_json_preview_in_email", True):
                    pretty = json.dumps(data, indent=2, ensure_ascii=False, default=str)
                    cap = self.r.get("max_rows_previewed_in_email", 10)
                    lines = pretty.splitlines()
                    if len(lines) > cap * 3:
                        pretty = "\n".join(lines[:cap * 3]) + "\n  … (truncated, full JSON attached/saved)"
                    html.append(f"<details><summary>Full extracted JSON</summary>"
                                f"<pre style='background:#f6f8fa;padding:8px'>{escape(pretty)}</pre></details>")
                    text += ["", "Extracted JSON (preview):", pretty]
            elif r["status"] == "schema_mismatch":
                msg = f"Extracted, but expected field(s) missing: {', '.join(r['missing_keys'])}"
                text.append(f"Status: NEEDS REVIEW — {msg}")
                html.append(f"<p>Status: <b style='color:#d97706'>Needs review</b> — {escape(msg)}</p>")
            elif r["status"] == "empty":
                msg = "No readable content could be extracted from this PDF."
                text.append(f"Status: FAILED — {msg}")
                html.append(f"<p>Status: <b style='color:red'>Failed</b> — {escape(msg)}</p>")
            else:
                msg = f"Processing error: {r.get('error')}"
                text.append(f"Status: ERROR — {msg}")
                html.append(f"<p>Status: <b style='color:red'>Error</b> — {escape(msg)}</p>")
            text.append("")

        if escalated:
            w = self.r.get("escalation_wording", "")
            text += ["", w]
            html.append(f"<p style='background:#fef3c7;padding:8px;border-left:4px solid #d97706'>"
                        f"⚠ {escape(w)}</p>")

        text.append(self._footer_text())
        html.append(self._footer_html())
        return subject, "\n".join(text), "<html><body style='font-family:Arial,sans-serif'>" + "".join(html) + "</body></html>"

    @staticmethod
    def _kv_preview(data: dict, limit: int = 12) -> list[tuple[str, str]]:
        """Pick the friendliest top-level fields for the email body."""
        items = [(k, v) for k, v in data.items()
                 if not k.startswith("_") and not isinstance(v, (dict, list))]
        return items[:limit]

    # ---------- EXAMPLE 2: Excel reply ----------------------------------------
    def excel_reply(self, sender_name: str, filename: str, norm_report: dict,
                    anomalies: list[dict], insights: dict,
                    cleaned_path: Path | None, escalated: bool) -> tuple[str, str, str]:
        label = insights.get("profile", "Dataset")
        subject = (f'{self.r.get("excel_subject_prefix", "Re: Normalised")} — '
                   f"{label}: {norm_report.get('rows_after', '?')} rows, "
                   f"{len(anomalies)} anomal{'y' if len(anomalies)==1 else 'ies'}")

        text = [self._greeting(sender_name), "",
                f'MailX has processed "{filename}" (profile: {label}). '
                f"Here's what was done and what we found:", ""]
        html = [f"<p>{escape(self._greeting(sender_name))}</p>",
                f"<p>MailX has processed <b>{escape(filename)}</b> "
                f"(profile: <b>{escape(label)}</b>). Summary below.</p>"]

        # 1 — normalisation report
        text.append(f"1) NORMALISATION")
        text.append(f"   Rows received: {norm_report.get('rows_before')}")
        text.append(f"   Duplicate rows removed: {norm_report.get('duplicates_removed', 0)}")
        text.append(f"   Rows after cleaning: {norm_report.get('rows_after')}")
        text.append("   Whitespace trimmed, column names standardised, dates/numbers normalised.")
        html.append("<h3>1) Normalisation</h3><ul>"
                    f"<li>Rows received: <b>{norm_report.get('rows_before')}</b></li>"
                    f"<li>Duplicate rows removed: <b>{norm_report.get('duplicates_removed', 0)}</b></li>"
                    f"<li>Rows after cleaning: <b>{norm_report.get('rows_after')}</b></li>"
                    "<li>Whitespace trimmed, column names standardised, dates & numbers normalised.</li></ul>")

        # 2 — insights
        text.append("")
        text.append("2) KEY INSIGHTS")
        html.append("<h3>2) Key insights</h3><ul>")
        if "total_revenue" in insights:
            text.append(f"   • Total revenue: ${insights['total_revenue']:,.2f}")
            html.append(f"<li>Total revenue: <b>${insights['total_revenue']:,.2f}</b></li>")
        if "avg_order_value" in insights:
            text.append(f"   • Average order value: ${insights['avg_order_value']:,.2f}")
            html.append(f"<li>Average order value: <b>${insights['avg_order_value']:,.2f}</b></li>")
        if "trend_change_pct" in insights:
            pct = insights["trend_change_pct"]
            arrow = "▲" if pct >= 0 else "▼"
            text.append(f"   • Revenue trend (first→last month): {arrow} {abs(pct)}%")
            html.append(f"<li>Revenue trend (first → last month): {arrow} <b>{abs(pct)}%</b></li>")

        for key, title in (("top_products", "Top products"), ("top_regions", "Top regions"),
                           ("top_reps", "Top sales reps")):
            if insights.get(key):
                text.append(f"   {title}:")
                html.append(f"<li>{title}:<ol>")
                for row in insights[key]:
                    text.append(f"      - {row['name']}: ${row['value']:,.2f}")
                    html.append(f"<li>{escape(str(row['name']))}: ${row['value']:,.2f}</li>")
                html.append("</ol></li>")
        if insights.get("monthly_trend"):
            text.append("   Monthly revenue:")
            html.append("<li>Monthly revenue:<ul>")
            for row in insights["monthly_trend"]:
                text.append(f"      - {row['month']}: ${row['value']:,.2f}")
                html.append(f"<li>{row['month']}: ${row['value']:,.2f}</li>")
            html.append("</ul></li>")
        if insights.get("column_profile"):
            text.append("   Column profile:")
            html.append("<li>Column profile:<ul>")
            for c in insights["column_profile"]:
                text.append(f"      - {c['column']}: {c['non_empty']} filled, {c['unique']} unique")
                html.append(f"<li>{escape(c['column'])}: {c['non_empty']} filled, {c['unique']} unique</li>")
            html.append("</ul></li>")
        html.append("</ul>")

        # 3 — anomalies
        text.append("")
        text.append(f"3) ANOMALIES — {len(anomalies)} record(s) flagged")
        html.append(f"<h3>3) Anomalies — {len(anomalies)} record(s) flagged</h3>")
        cap = self.r.get("max_rows_previewed_in_email", 10)
        if anomalies:
            html.append("<table border='1' cellpadding='6' cellspacing='0' style='border-collapse:collapse'>"
                        "<tr style='background:#f1f5f9'><th>Row</th><th>Column</th><th>Value</th><th>Reason</th></tr>")
            for a in anomalies[:cap]:
                text.append(f"   • row {a['row']} | {a['column']} = {a['value']} — {a['reason']}")
                html.append(f"<tr><td>{a['row']}</td><td>{escape(str(a['column']))}</td>"
                            f"<td>{escape(str(a['value']))}</td><td>{escape(a['reason'])}</td></tr>")
            html.append("</table>")
            if len(anomalies) > cap:
                note = f"… plus {len(anomalies) - cap} more (full list in the run log)."
                text.append(f"   {note}")
                html.append(f"<p><i>{escape(note)}</i></p>")
        else:
            text.append("   None — data looks clean.")
            html.append("<p>None — data looks clean. ✅</p>")

        # 4 — deliverable
        text.append("")
        if cleaned_path:
            text.append(f"The cleaned file is attached: {Path(cleaned_path).name}")
            html.append(f"<p>📎 The cleaned file is attached: <b>{escape(Path(cleaned_path).name)}</b></p>")

        if escalated:
            w = self.r.get("escalation_wording", "")
            text += ["", w]
            html.append(f"<p style='background:#fef3c7;padding:8px;border-left:4px solid #d97706'>"
                        f"⚠ {escape(w)}</p>")

        text.append(self._footer_text())
        html.append(self._footer_html())
        return subject, "\n".join(text), "<html><body style='font-family:Arial,sans-serif'>" + "".join(html) + "</body></html>"


# ---------------------------------------------------------------------------
# SECTION 8 — Shared pipeline plumbing
# ---------------------------------------------------------------------------
def get_incoming(cfg: dict, mailbox: Mailbox | None, trigger: str,
                 selftest_files: list[Path] | None, log: RunLogger) -> list[dict]:
    """Return incoming 'emails' either from the live mailbox or, in selftest,
    built from local sample files."""
    if selftest_files is not None:
        if not selftest_files:
            log.warn(f"Selftest: no sample files provided for trigger '{trigger}'")
            return []
        raw, msg = build_fake_message(
            sender="Jane Demo <jane.demo@example.com>", subject=trigger,
            attachment_paths=selftest_files)
        return [{"uid": "selftest", "raw": raw, "msg": msg}]
    return mailbox.fetch_triggered_messages(trigger)


# ---------------------------------------------------------------------------
# SECTION 9 — The two pipelines
# ---------------------------------------------------------------------------
def pdf_pipeline(cfg: dict, selftest_files: list[Path] | None = None) -> list[dict]:
    """
    EXAMPLE 1 — 'Process PDF MailX'
    download PDF(s) -> DocuExtract -> JSON/CSV to fixed folder ->
    validate expected keys -> escalate on mismatch/empty -> professional reply.
    Handles ANY number of PDFs per email, each logged individually.
    """
    trigger = cfg["rules"]["pdf_trigger_subject"]
    log = RunLogger(cfg, "pdf")
    log.info(f"=== MailX v{VERSION} | PDF pipeline | trigger: '{trigger}' ===")
    mailbox = Mailbox(cfg, log)
    extractor = DocuExtractClient(cfg, log)
    composer = ReplyComposer(cfg)
    esc_cfg = cfg["escalation"]
    summaries = []

    try:
        incoming = get_incoming(cfg, mailbox, trigger, selftest_files, log)
        log.info(f"{len(incoming)} matching email(s) found")
        for item in incoming:
            msg, sender_name, sender_addr = item["msg"], *sender_of(item["msg"])
            log.save_email_copy(item["raw"])
            log.info(f"From: {sender_name} <{sender_addr}> | Subject: {decode_str(msg.get('Subject',''))}")

            results, escalated = [], False
            attachments = list(iter_attachments(msg, cfg["rules"]["pdf_allowed_extensions"]))
            if not attachments:
                log.event("email", "skipped", "no PDF attachments found")
            for fname, payload in attachments:
                saved = log.save_attachment(fname, payload)
                res = extractor.extract(saved)
                res["file"] = fname
                results.append(res)

                if res["status"] == "ok":
                    log.event(fname, "processed",
                              f"JSON -> {res['json_path']}" +
                              (f" | CSV -> {res['csv_path']}" if res.get("csv_path") else ""))
                elif res["status"] == "schema_mismatch":
                    log.event(fname, "schema_mismatch",
                              f"missing keys: {', '.join(res['missing_keys'])}")
                    if esc_cfg.get("trigger_on_missing_expected_keys", True):
                        escalated = True
                        mailbox.send_escalation(
                            f"Schema mismatch in '{fname}'",
                            {"file": fname, "missing_keys": res["missing_keys"],
                             "sender": sender_addr, "json": res.get("json_path")})
                elif res["status"] == "empty":
                    log.event(fname, "empty", "DocuExtract returned nothing")
                    if esc_cfg.get("trigger_on_empty_pdf_result", True):
                        escalated = True
                        mailbox.send_escalation(
                            f"Empty extraction for '{fname}'",
                            {"file": fname, "sender": sender_addr})
                else:
                    log.event(fname, "error", str(res.get("error")))
                    if esc_cfg.get("trigger_on_unreadable_attachment", True):
                        escalated = True
                        mailbox.send_escalation(
                            f"Could not process '{fname}'",
                            {"file": fname, "error": res.get("error"), "sender": sender_addr})

            if results:
                subject, text_body, html_body = composer.pdf_reply(sender_name, results, escalated)
                reply = mailbox.send_reply(msg, sender_addr, subject, text_body, html_body)
                log.save_reply_eml(reply)
                summaries.append(log.finish({"pipeline": "pdf", "sender": sender_addr,
                                             "documents": len(results), "escalated": escalated}))
    except Exception:
        log.error("Pipeline crashed:\n" + traceback.format_exc())
        log.finish({"pipeline": "pdf", "status": "crashed"})
        raise
    return summaries


def excel_pipeline(cfg: dict, selftest_files: list[Path] | None = None) -> list[dict]:
    """
    EXAMPLE 2 — 'Normalize Excel MailX'
    download .xlsx/.csv -> pick business profile from FILENAME -> normalise
    (dedupe, trim, standardise) -> anomaly scan -> insights -> cleaned file +
    insight summary replied on the same thread.
    """
    trigger = cfg["rules"]["excel_trigger_subject"]
    log = RunLogger(cfg, "excel")
    log.info(f"=== MailX v{VERSION} | Excel pipeline | trigger: '{trigger}' ===")
    mailbox = Mailbox(cfg, log)
    engine = ExcelEngine(cfg, log)
    composer = ReplyComposer(cfg)
    esc_cfg = cfg["escalation"]
    summaries = []

    try:
        incoming = get_incoming(cfg, mailbox, trigger, selftest_files, log)
        log.info(f"{len(incoming)} matching email(s) found")
        for item in incoming:
            msg, sender_name, sender_addr = item["msg"], *sender_of(item["msg"])
            log.save_email_copy(item["raw"])
            log.info(f"From: {sender_name} <{sender_addr}> | Subject: {decode_str(msg.get('Subject',''))}")

            attachments = list(iter_attachments(msg, cfg["rules"]["excel_allowed_extensions"]))
            if not attachments:
                log.event("email", "skipped", "no .xlsx/.csv attachments found")

            for fname, payload in attachments:
                escalated = False
                saved = log.save_attachment(fname, payload)
                profile = engine.resolve_profile(fname)

                try:
                    df_raw = engine.load(saved)
                except Exception as exc:
                    log.event(fname, "error", f"unreadable: {exc}")
                    if esc_cfg.get("trigger_on_unreadable_attachment", True):
                        mailbox.send_escalation(f"Unreadable spreadsheet '{fname}'",
                                                {"file": fname, "error": str(exc), "sender": sender_addr})
                    continue

                df, norm_report = engine.normalize(df_raw)
                if len(df) == 0 and esc_cfg.get("trigger_on_empty_excel_after_cleaning", True):
                    escalated = True
                    mailbox.send_escalation(f"'{fname}' had 0 rows after cleaning",
                                            {"file": fname, "sender": sender_addr,
                                             "norm_report": norm_report})

                anomalies = engine.detect_anomalies(df)
                insights = engine.compute_insights(df, profile)
                cleaned = engine.save_cleaned(df, fname)
                log.save_output(f"{Path(fname).stem}_insights.json",
                                json.dumps({"normalization": norm_report, "insights": insights,
                                            "anomalies": anomalies}, indent=2, default=str))
                log.event(fname, "processed",
                          f"{norm_report['rows_before']}→{norm_report['rows_after']} rows, "
                          f"{norm_report.get('duplicates_removed', 0)} dupes removed, "
                          f"{len(anomalies)} anomalies, cleaned -> {cleaned}")

                attach = [cleaned] if cfg["excel"].get("attach_cleaned_file_to_reply", True) else []
                subject, text_body, html_body = composer.excel_reply(
                    sender_name, fname, norm_report, anomalies, insights, cleaned, escalated)
                reply = mailbox.send_reply(msg, sender_addr, subject, text_body, html_body,
                                           attachments=attach)
                log.save_reply_eml(reply)
                summaries.append(log.finish({"pipeline": "excel", "sender": sender_addr,
                                             "file": fname, "profile": profile.get("label"),
                                             "rows": norm_report["rows_after"],
                                             "anomalies": len(anomalies), "escalated": escalated}))
    except Exception:
        log.error("Pipeline crashed:\n" + traceback.format_exc())
        log.finish({"pipeline": "excel", "status": "crashed"})
        raise
    return summaries


# ---------------------------------------------------------------------------
# SECTION 10 — CLI entry point
# ---------------------------------------------------------------------------
def selftest(cfg: dict) -> None:
    """Rehearse BOTH pipelines fully offline using the files in samples/.
    Nothing is sent; replies land as reply.eml inside each run folder."""
    samples = resolve_path("samples")
    pdfs = sorted(samples.glob("*.pdf"))
    sheets = sorted([p for p in samples.iterdir() if p.suffix.lower() in (".xlsx", ".csv")]) \
        if samples.exists() else []
    print(f"Selftest samples -> PDFs: {[p.name for p in pdfs]} | Sheets: {[p.name for p in sheets]}")
    if pdfs:
        pdf_pipeline(cfg, selftest_files=pdfs)
    if sheets:
        excel_pipeline(cfg, selftest_files=sheets)
    print("\nSelftest finished. Inspect storage/runs/<timestamp>_* for logs, replies and outputs.")


def main(argv=None):
    ap = argparse.ArgumentParser(description="MailX — Intelligent Email Operations")
    ap.add_argument("--pdf", action="store_true", help="run only the PDF pipeline")
    ap.add_argument("--excel", action="store_true", help="run only the Excel pipeline")
    ap.add_argument("--all", action="store_true", help="run both pipelines (default)")
    ap.add_argument("--selftest", action="store_true", help="offline rehearsal using samples/")
    ap.add_argument("--config", default=None, help="path to an alternative config.json")
    args = ap.parse_args(argv)

    cfg = load_config(args.config)
    if args.selftest:
        selftest(cfg)
        return
    if args.pdf and not args.excel:
        pdf_pipeline(cfg)
    elif args.excel and not args.pdf:
        excel_pipeline(cfg)
    else:  # --all or no flags
        pdf_pipeline(cfg)
        excel_pipeline(cfg)


if __name__ == "__main__":
    main()
