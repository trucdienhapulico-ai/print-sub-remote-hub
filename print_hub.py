#!/usr/bin/env python3
"""Remote Print Worker & Submitter for Antigravity + Google Sheets Hub.

Works with:
  - SubHub Print_sub  (default: 1CJTfJ2qgMt5-oNJ2bNSbqLmax3mu8MNtnVFJbUWvvXA)
  - Master Hub CMMSCORE (default: 1waQ_1IHs_gfORiQY1_aGRWfJqTiz3JHusVwBJ9t_uMM)

Subcommands:
  - status           : Check local printer health (Spooler, USB/Port, A4 DevMode, SumatraPDF)
  - printers         : List printers registered on Print_sub, CMMSCORE!Printers, and local Windows
  - list             : List print queue jobs from SubHub Print_sub or Master Print_Hub
  - submit           : Submit a remote print job from ANY PC to Print_sub (and optionally Master Print_Hub)
  - run              : Execute PENDING print jobs targeting this PC's printer and update Hub status
  - print-file       : Directly print a local file, URL, Drive/Docs/Sheets link, or inline text
  - register-printer : Register a local Windows printer into Print_sub!R:V and CMMSCORE!Printers
  - test-page        : Generate (and optionally print) a 1-page A4 Vietnamese calibration sheet
"""

from __future__ import annotations

import argparse
import datetime as dt
import getpass
import html
import json
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

# Ensure clean UTF-8 output on Windows consoles
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config.json"
LOCAL_CONFIG_PATH = BASE_DIR / "config.local.json"

# Column indexes in Print_sub!A:P (0-based, 16 cols)
SUB_JOB_ID = 0
SUB_SOURCE_TYPE = 1
SUB_SOURCE_REF = 2
SUB_DOC_TITLE = 3
SUB_TARGET_PRINTER = 4
SUB_PAPER_SIZE = 5
SUB_PRINT_MODE = 6
SUB_COPIES = 7
SUB_PAGE_RANGE = 8
SUB_PRIORITY = 9
SUB_REQUESTED_BY = 10
SUB_REQUESTED_AT = 11
SUB_HUB_SYNC_STATUS = 12  # M
SUB_PRINT_STATUS = 13     # N
SUB_PRINT_NOTE = 14       # O
SUB_SYNCED_AT = 15        # P

# Column indexes in Master CMMSCORE Print_Hub!A:R (0-based, 18 cols)
MH_JOB_ID = 0
MH_SOURCE_HUB_ID = 1
MH_SOURCE_TYPE = 2
MH_SOURCE_REF = 3
MH_DOC_TITLE = 4
MH_TARGET_PRINTER = 5
MH_PAPER_SIZE = 6
MH_PRINT_MODE = 7
MH_COPIES = 8
MH_PAGE_RANGE = 9
MH_PRIORITY = 10
MH_REQUESTED_BY = 11
MH_REQUESTED_AT = 12
MH_PRINT_STATUS = 13      # N
MH_PRINT_NOTE = 14        # O
MH_PRINTED_AT = 15        # P
MH_SYNC_STATUS = 16       # Q
MH_SYNCED_AT = 17         # R

PAPER_MAP = {
    "a4": "A4",
    "a5": "A5",
    "a6": "A6",
    "b5": "B5",
    "letter": "letter",
    "legal": "legal",
    "folio": "Folio",
}

GOOGLE_NATIVE_MIMES = {
    "application/vnd.google-apps.document": "gdoc",
    "application/vnd.google-apps.spreadsheet": "gsheet",
    "application/vnd.google-apps.presentation": "gslides",
    "application/vnd.google-apps.drawing": "gdrawing",
}

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}
WORD_EXTS = {".doc", ".docx", ".rtf"}
EXCEL_EXTS = {".xls", ".xlsx", ".xlsm", ".csv"}
PPT_EXTS = {".ppt", ".pptx"}
TEXT_EXTS = {".txt", ".md", ".log", ".json", ".xml", ".yaml", ".yml"}
HTML_EXTS = {".html", ".htm"}


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    merged = dict(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k] = deep_merge(merged[k], v)
        else:
            merged[k] = v
    return merged


def load_config() -> dict[str, Any]:
    with CONFIG_PATH.open("r", encoding="utf-8") as f:
        cfg = json.load(f)
    if LOCAL_CONFIG_PATH.is_file():
        with LOCAL_CONFIG_PATH.open("r", encoding="utf-8") as f:
            local_cfg = json.load(f)
        cfg = deep_merge(cfg, local_cfg)
    return cfg


def resolve_path(path_str: str) -> Path:
    p = Path(path_str)
    return p if p.is_absolute() else (BASE_DIR / p).resolve()


def now_str() -> str:
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def default_requester(cfg: dict[str, Any]) -> str:
    req = (cfg.get("default_requested_by") or "").strip()
    if req:
        return req
    return getpass.getuser() or os.environ.get("COMPUTERNAME", "remote_user")


def sanitize_filename(name: str, fallback: str = "document") -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", (name or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned[:100] if cleaned else fallback


def extract_link_from_cell(cell_text: str) -> str:
    """Extract URL from plain text or markdown link '[label](url)' returned by read-links."""
    text = (cell_text or "").strip()
    if not text:
        return ""
    m = re.search(r"\[[^\]]*\]\((https?://[^)\s]+)\)", text)
    if m:
        return m.group(1).strip()
    m_url = re.search(r"(https?://[^\s<>\"']+)", text)
    if m_url:
        return m_url.group(1).strip().rstrip(".,;)")
    return text


def run_cli(
    cmd: list[str],
    account: str | None = None,
    timeout: int = 120,
) -> subprocess.CompletedProcess[str]:
    env = os.environ.copy()
    if account:
        env["AGY_ACCOUNT"] = account
    else:
        env.pop("AGY_ACCOUNT", None)
    resolved = shutil.which(cmd[0]) or cmd[0]
    full_cmd = [resolved, *cmd[1:]]
    return subprocess.run(
        full_cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
        timeout=timeout,
    )


def account_candidates(preferred: str | None, pool: list[str] | None) -> list[str | None]:
    """Build ordered deduplicated list of accounts to try (None = default signed-in account)."""
    ordered: list[str | None] = []
    if preferred and preferred.strip():
        ordered.append(preferred.strip())
    ordered.append(None)  # Always try default account on the current machine
    for acc in pool or []:
        a = (acc or "").strip()
        if a and a not in ordered:
            ordered.append(a)
    return ordered


def run_gsheets_cmd(
    cfg: dict[str, Any],
    args: list[str],
    preferred_account: str | None = None,
) -> subprocess.CompletedProcess[str]:
    errors = []
    for acc in account_candidates(preferred_account, cfg.get("gsheets_accounts")):
        proc = run_cli(["gsheets", *args], account=acc)
        if proc.returncode == 0:
            return proc
        msg = (proc.stderr or proc.stdout).strip()
        if "matches no signed-in account" in msg:
            continue
        errors.append(f"{acc or 'default'}: {msg[:200]}")
        # Only fall back on auth/permission issues; fail fast on syntax errors
        if not any(k in msg.lower() for k in ("403", "404", "forbidden", "permission", "not found", "unauth")):
            break
    raise RuntimeError(
        "Không gọi được gsheets (kiểm tra đã đăng nhập Google đúng tài khoản được cấp quyền Hub chưa). "
        + " | ".join(errors)
    )


def list_windows_printers() -> list[dict[str, Any]]:
    ps_cmd = (
        "Get-Printer | Select-Object Name, DriverName, PortName, PrinterStatus, Shared | "
        "ConvertTo-Json -Compress"
    )
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_cmd],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=20,
    )
    if proc.returncode != 0 or not proc.stdout.strip():
        return []
    data = json.loads(proc.stdout.strip())
    return data if isinstance(data, list) else [data]


def get_printer_health(cfg: dict[str, Any], printer_id: str | None = None) -> dict[str, Any]:
    pid = printer_id or cfg.get("default_printer_id", "")
    printers = cfg.get("printers") or {}
    if not pid or pid not in printers:
        raise ValueError(
            f"Chưa cấu hình máy in cục bộ cho mã '{pid or '(trống)'}' trong config.local.json. "
            "Chạy setup.ps1 (chế độ Station) nếu máy này có cắm máy in, hoặc dùng lệnh 'submit' để gửi lệnh in từ xa."
        )
    pinfo = printers[pid]
    sys_name = pinfo["system_name"]

    result: dict[str, Any] = {
        "printer_id": pid,
        "system_name": sys_name,
        "port": pinfo.get("port", ""),
        "host": os.environ.get("COMPUTERNAME", ""),
        "ready": False,
        "issues": [],
    }

    # Check SumatraPDF
    sumatra = resolve_path(cfg["tools"]["sumatra_exe"])
    result["sumatra_ok"] = sumatra.is_file()
    result["sumatra_exe"] = str(sumatra)
    if not result["sumatra_ok"]:
        result["issues"].append(f"Thiếu SumatraPDF tại {sumatra} (chạy setup.ps1 để tải tự động)")

    # Check Windows printer via pywin32
    try:
        import win32print

        h = win32print.OpenPrinter(sys_name)
        try:
            info2 = win32print.GetPrinter(h, 2)
            info9 = win32print.GetPrinter(h, 9)
            status_bits = info2["Status"]
            attrs = info2["Attributes"]
            work_offline = bool(attrs & win32print.PRINTER_ATTRIBUTE_WORK_OFFLINE)
            dm9 = info9.get("pDevMode")
            dm2 = info2.get("pDevMode")
            paper_code = getattr(dm9 or dm2, "PaperSize", None)
            result["printer_found"] = True
            result["win32_status"] = status_bits
            result["work_offline"] = work_offline
            result["queued_jobs"] = info2["cJobs"]
            result["devmode_paper_code"] = paper_code
            result["devmode_is_a4"] = (paper_code == 9)
            result["default_printer"] = (win32print.GetDefaultPrinter() == sys_name)
            if work_offline:
                result["issues"].append("Máy in đang ở trạng thái WorkOffline")
            if status_bits != 0:
                result["issues"].append(f"Win32 printer status != 0 (code={status_bits})")
        finally:
            win32print.ClosePrinter(h)
    except Exception as e:
        result["printer_found"] = False
        result["issues"].append(f"Không mở được máy in Windows '{sys_name}': {e}")

    # Check Print Spooler + optional USB PnP device
    vid_pid = (pinfo.get("usb_vid_pid") or "").strip()
    is_usb = pinfo.get("port", "").upper().startswith("USB")
    usb_filter = f"$_.InstanceId -match '{vid_pid}|USBPRINT'" if vid_pid else "$_.InstanceId -match 'USBPRINT'"
    ps_cmd = (
        "$sp = (Get-Service Spooler -ErrorAction SilentlyContinue).Status.ToString(); "
        f"$usb = Get-PnpDevice -ErrorAction SilentlyContinue | Where-Object {{ {usb_filter} -and $_.Present -eq $true -and $_.Status -eq 'OK' }}; "
        "[PSCustomObject]@{ Spooler=$sp; UsbPresent=($null -ne $usb); UsbCount=@($usb).Count } | ConvertTo-Json -Compress"
    )
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_cmd],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=20,
    )
    if proc.returncode == 0 and proc.stdout.strip():
        try:
            ps_data = json.loads(proc.stdout.strip())
            result["spooler"] = ps_data.get("Spooler")
            result["usb_present"] = bool(ps_data.get("UsbPresent")) if is_usb else None
            if result["spooler"] != "Running":
                result["issues"].append(f"Dịch vụ Print Spooler không chạy ({result['spooler']})")
            if is_usb and not result["usb_present"]:
                result["issues"].append("Không phát hiện máy in USB đang cắm/bật (USB device not present)")
        except json.JSONDecodeError:
            result["issues"].append(f"Không đọc được trạng thái Spooler/USB: {proc.stdout.strip()}")
    else:
        result["issues"].append(f"Lỗi kiểm tra Spooler/USB: {proc.stderr.strip()}")

    result["ready"] = len(result["issues"]) == 0
    return result


def read_hub_jobs(cfg: dict[str, Any], hub: str = "subhub") -> list[dict[str, Any]]:
    if hub == "subhub":
        sub = cfg["subhub"]
        rng = f"{sub['sheet_name']}!A1:P200"
        proc = run_gsheets_cmd(
            cfg,
            ["readonly", "read-links", sub["spreadsheet_id"], rng, "--json"],
            preferred_account=sub.get("gsheets_account"),
        )
        rows = json.loads(proc.stdout)
        jobs: list[dict[str, Any]] = []
        for idx, raw in enumerate(rows[1:], start=2):
            padded = list(raw) + [""] * max(0, 16 - len(raw))
            if not any(str(c).strip() for c in padded[:13]):
                continue
            source_ref_raw = str(padded[SUB_SOURCE_REF]).strip()
            jobs.append(
                {
                    "hub": "subhub",
                    "row": idx,
                    "job_id": str(padded[SUB_JOB_ID]).strip() or f"ROW-{idx}",
                    "source_hub_id": sub.get("source_hub_id", ""),
                    "data_source_type": str(padded[SUB_SOURCE_TYPE]).strip(),
                    "source_ref_raw": source_ref_raw,
                    "source_ref": extract_link_from_cell(source_ref_raw),
                    "document_title": str(padded[SUB_DOC_TITLE]).strip(),
                    "target_printer": str(padded[SUB_TARGET_PRINTER]).strip(),
                    "paper_size": str(padded[SUB_PAPER_SIZE]).strip() or "A4",
                    "print_mode": str(padded[SUB_PRINT_MODE]).strip() or "1 mặt - Đen trắng",
                    "copies_raw": str(padded[SUB_COPIES]).strip() or "1",
                    "page_range": str(padded[SUB_PAGE_RANGE]).strip() or "All",
                    "priority": str(padded[SUB_PRIORITY]).strip(),
                    "requested_by": str(padded[SUB_REQUESTED_BY]).strip(),
                    "requested_at": str(padded[SUB_REQUESTED_AT]).strip(),
                    "hub_sync_status": str(padded[SUB_HUB_SYNC_STATUS]).strip().upper(),
                    "print_status": str(padded[SUB_PRINT_STATUS]).strip().upper(),
                    "print_note": str(padded[SUB_PRINT_NOTE]).strip(),
                    "synced_at": str(padded[SUB_SYNCED_AT]).strip(),
                }
            )
        return jobs

    if hub == "master":
        mh = cfg["master_hub"]
        rng = f"{mh['print_hub_sheet']}!A1:R200"
        proc = run_gsheets_cmd(
            cfg,
            ["readonly", "read-links", mh["spreadsheet_id"], rng, "--json"],
            preferred_account=mh.get("gsheets_account"),
        )
        rows = json.loads(proc.stdout)
        jobs = []
        for idx, raw in enumerate(rows[1:], start=2):
            padded = list(raw) + [""] * max(0, 18 - len(raw))
            if not any(str(c).strip() for c in padded[:14]):
                continue
            source_ref_raw = str(padded[MH_SOURCE_REF]).strip()
            p_status = str(padded[MH_PRINT_STATUS]).strip().upper()
            s_status = str(padded[MH_SYNC_STATUS]).strip().upper()
            # On Master Print_Hub, pending jobs have print_status=PENDING and sync_status != SKIP
            effective_queue_status = "SKIP" if s_status == "SKIP" else p_status
            jobs.append(
                {
                    "hub": "master",
                    "row": idx,
                    "job_id": str(padded[MH_JOB_ID]).strip() or f"ROW-{idx}",
                    "source_hub_id": str(padded[MH_SOURCE_HUB_ID]).strip(),
                    "data_source_type": str(padded[MH_SOURCE_TYPE]).strip(),
                    "source_ref_raw": source_ref_raw,
                    "source_ref": extract_link_from_cell(source_ref_raw),
                    "document_title": str(padded[MH_DOC_TITLE]).strip(),
                    "target_printer": str(padded[MH_TARGET_PRINTER]).strip(),
                    "paper_size": str(padded[MH_PAPER_SIZE]).strip() or "A4",
                    "print_mode": str(padded[MH_PRINT_MODE]).strip() or "1 mặt - Đen trắng",
                    "copies_raw": str(padded[MH_COPIES]).strip() or "1",
                    "page_range": str(padded[MH_PAGE_RANGE]).strip() or "All",
                    "priority": str(padded[MH_PRIORITY]).strip(),
                    "requested_by": str(padded[MH_REQUESTED_BY]).strip(),
                    "requested_at": str(padded[MH_REQUESTED_AT]).strip(),
                    "hub_sync_status": effective_queue_status,
                    "print_status": p_status,
                    "print_note": str(padded[MH_PRINT_NOTE]).strip(),
                    "synced_at": str(padded[MH_SYNCED_AT]).strip(),
                }
            )
        return jobs

    raise ValueError(f"Hub không hợp lệ: {hub} (chỉ hỗ trợ 'subhub' hoặc 'master')")


def gsheets_batch_ops(
    cfg: dict[str, Any],
    spreadsheet_id: str,
    ops: list[dict[str, Any]],
    preferred_account: str | None = None,
) -> None:
    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".json", encoding="utf-8", delete=False
    ) as tf:
        json.dump(ops, tf, ensure_ascii=False)
        batch_path = tf.name
    try:
        run_gsheets_cmd(
            cfg,
            ["mutate", "batch", spreadsheet_id, "-f", batch_path],
            preferred_account=preferred_account,
        )
    finally:
        try:
            os.remove(batch_path)
        except OSError:
            pass


def update_hub_job_status(
    cfg: dict[str, Any],
    hub: str,
    row: int,
    hub_sync_status: str,
    print_status: str,
    print_note: str,
    synced_at: str | None = None,
) -> None:
    ts = synced_at or now_str()
    if hub == "subhub":
        sub = cfg["subhub"]
        gsheets_batch_ops(
            cfg,
            sub["spreadsheet_id"],
            [
                {
                    "op": "write",
                    "range": f"{sub['sheet_name']}!M{row}:P{row}",
                    "data": [[hub_sync_status, print_status, print_note, ts]],
                }
            ],
            preferred_account=sub.get("gsheets_account"),
        )
    elif hub == "master":
        mh = cfg["master_hub"]
        printed_at = ts if print_status == "PRINTED" else ""
        gsheets_batch_ops(
            cfg,
            mh["spreadsheet_id"],
            [
                {
                    "op": "write",
                    "range": f"{mh['print_hub_sheet']}!N{row}:R{row}",
                    "data": [[print_status, print_note, printed_at, hub_sync_status, ts]],
                }
            ],
            preferred_account=mh.get("gsheets_account"),
        )


def append_subhub_job(
    cfg: dict[str, Any],
    job_id: str,
    source_type: str,
    source_ref: str,
    title: str,
    printer_id: str,
    paper_size: str,
    print_mode: str,
    copies: int,
    page_range: str,
    priority: str,
    requested_by: str,
    hub_sync_status: str,
    print_status: str,
    print_note: str,
) -> None:
    sub = cfg["subhub"]
    ts = now_str()
    gsheets_batch_ops(
        cfg,
        sub["spreadsheet_id"],
        [
            {
                "op": "append",
                "range": f"{sub['sheet_name']}!A1:P1",
                "data": [
                    [
                        job_id,
                        source_type,
                        source_ref,
                        title,
                        printer_id,
                        paper_size,
                        print_mode,
                        str(copies),
                        page_range,
                        priority,
                        requested_by,
                        ts,
                        hub_sync_status,
                        print_status,
                        print_note,
                        ts if print_status else "",
                    ]
                ],
            }
        ],
        preferred_account=sub.get("gsheets_account"),
    )


def append_master_print_hub_job(
    cfg: dict[str, Any],
    job_id: str,
    source_hub_id: str,
    source_type: str,
    source_ref: str,
    title: str,
    printer_id: str,
    paper_size: str,
    print_mode: str,
    copies: int,
    page_range: str,
    priority: str,
    requested_by: str,
    print_status: str,
    print_note: str,
    sync_status: str,
) -> None:
    mh = cfg["master_hub"]
    ts = now_str()
    gsheets_batch_ops(
        cfg,
        mh["spreadsheet_id"],
        [
            {
                "op": "append",
                "range": f"{mh['print_hub_sheet']}!A1:R1",
                "data": [
                    [
                        job_id,
                        source_hub_id,
                        source_type,
                        source_ref,
                        title,
                        printer_id,
                        paper_size,
                        print_mode,
                        str(copies),
                        page_range,
                        priority,
                        requested_by,
                        ts,
                        print_status,
                        print_note,
                        ts if print_status == "PRINTED" else "",
                        sync_status,
                        ts,
                    ]
                ],
            }
        ],
        preferred_account=mh.get("gsheets_account"),
    )


def detect_source_type(source_ref: str, explicit_type: str | None = None) -> str:
    if explicit_type and explicit_type.strip() and explicit_type.strip().lower() != "auto":
        return explicit_type.strip()
    ref = (source_ref or "").strip()
    gkind, _, _ = parse_google_url(ref)
    if gkind == "gsheet":
        return "Google Sheets"
    if gkind == "gdoc":
        return "Google Docs"
    if gkind == "gslides":
        return "Google Slides"
    if gkind == "gdrive":
        return "Google Drive File"
    if ref.lower().startswith(("http://", "https://")):
        return "PDF URL" if ref.lower().split("?")[0].endswith(".pdf") else "Web URL"
    return "Local File"


def parse_google_url(ref: str) -> tuple[str | None, str | None, str | None]:
    """Return (kind, id, gid) for Google Docs/Sheets/Slides/Drive URLs."""
    m = re.search(r"docs\.google\.com/spreadsheets/d/([a-zA-Z0-9_-]+)", ref)
    if m:
        gid_m = re.search(r"[#&?]gid=(\d+)", ref)
        return ("gsheet", m.group(1), gid_m.group(1) if gid_m else None)
    m = re.search(r"docs\.google\.com/document/d/([a-zA-Z0-9_-]+)", ref)
    if m:
        return ("gdoc", m.group(1), None)
    m = re.search(r"docs\.google\.com/presentation/d/([a-zA-Z0-9_-]+)", ref)
    if m:
        return ("gslides", m.group(1), None)
    m = re.search(r"drive\.google\.com/file/d/([a-zA-Z0-9_-]+)", ref)
    if m:
        return ("gdrive", m.group(1), None)
    m = re.search(r"drive\.google\.com/(?:open|uc)\?[^#]*\bid=([a-zA-Z0-9_-]+)", ref)
    if m:
        return ("gdrive", m.group(1), None)
    return (None, None, None)


def is_html_login_or_error(path: Path) -> bool:
    try:
        head = path.read_bytes()[:1024].lstrip().lower()
    except OSError:
        return True
    if head.startswith(b"%pdf-"):
        return False
    return (
        head.startswith(b"<!doctype html")
        or head.startswith(b"<html")
        or b"accounts.google.com" in head
        or b"servicelogin" in head
    )


def download_public_url(url: str, dest: Path) -> Path:
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AntigravityPrintWorker/1.1"},
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        ctype = (resp.headers.get("Content-Type") or "").split(";")[0].strip().lower()
        cd = resp.headers.get("Content-Disposition") or ""
        data = resp.read()

    if not dest.suffix:
        ext = ""
        m_fn = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";\r\n]+)"?', cd, re.IGNORECASE)
        if m_fn:
            ext = Path(urllib.parse.unquote(m_fn.group(1))).suffix
        if not ext and ctype:
            ext = mimetypes.guess_extension(ctype) or ""
        if not ext and data.startswith(b"%PDF-"):
            ext = ".pdf"
        if ext:
            dest = dest.with_suffix(ext)

    dest.write_bytes(data)
    return dest


def fetch_source_file(
    cfg: dict[str, Any],
    source_ref: str,
    source_type: str,
    title: str,
    job_dir: Path,
) -> Path:
    """Download or locate source file into job_dir."""
    ref = (source_ref or "").strip()
    stype = (source_type or "").strip().lower()
    base_name = sanitize_filename(title, "print_job")

    if stype in {"text", "inline", "plain text", "văn bản", "ghi chú"}:
        txt_path = job_dir / f"{base_name}.txt"
        txt_path.write_text(ref, encoding="utf-8")
        return txt_path

    if not ref or (ref.startswith("(") and "dán link" in ref.lower()):
        raise ValueError("Thiếu đường dẫn / link tài liệu cần in ở cột source_ref")

    local_candidate = Path(ref.strip('"').strip("'"))
    if local_candidate.exists() and local_candidate.is_file():
        dst = job_dir / local_candidate.name
        shutil.copy2(local_candidate, dst)
        return dst

    gkind, gid_file, sheet_gid = parse_google_url(ref)

    if gkind is None and ("drive" in stype or "doc" in stype or "sheet" in stype):
        if re.fullmatch(r"[a-zA-Z0-9_-]{20,}", ref):
            gkind = "gdrive"
            gid_file = ref

    if gkind == "gsheet" and gid_file:
        out_pdf = job_dir / f"{base_name}.pdf"
        errors = []
        for acc in account_candidates(cfg["subhub"].get("gsheets_account"), cfg.get("gsheets_accounts")):
            proc = run_cli(
                ["gsheets", "readonly", "export", gid_file, str(out_pdf), "--format", "pdf"],
                account=acc,
            )
            if proc.returncode == 0 and out_pdf.exists() and out_pdf.stat().st_size > 100:
                return out_pdf
            msg = (proc.stderr or proc.stdout).strip()
            if "matches no signed-in account" not in msg:
                errors.append(f"{acc or 'default'}: {msg[:120]}")
        pub_url = f"https://docs.google.com/spreadsheets/d/{gid_file}/export?format=pdf&size=A4"
        if sheet_gid:
            pub_url += f"&gid={sheet_gid}"
        try:
            download_public_url(pub_url, out_pdf)
            if out_pdf.exists() and not is_html_login_or_error(out_pdf):
                return out_pdf
        except Exception:
            pass
        raise RuntimeError(
            "Không xuất được Google Sheet sang PDF (kiểm tra quyền chia sẻ). Chi tiết: "
            + " | ".join(errors)
        )

    if gkind in {"gdoc", "gslides", "gdrive"} and gid_file:
        errors = []
        for acc in account_candidates(None, cfg.get("gdrive_accounts")):
            info_proc = run_cli(
                ["gdrive", "readonly", "info", gid_file, "--json"], account=acc
            )
            if info_proc.returncode != 0:
                msg = (info_proc.stderr or info_proc.stdout).strip()
                if "matches no signed-in account" not in msg:
                    errors.append(f"{acc or 'default'}: {msg[:120]}")
                continue

            try:
                info = json.loads(info_proc.stdout)
            except json.JSONDecodeError:
                info = {}

            mime = info.get("mimeType", "")
            orig_name = sanitize_filename(info.get("name", "") or base_name, base_name)

            if mime in GOOGLE_NATIVE_MIMES or gkind in {"gdoc", "gslides"}:
                out_pdf = job_dir / f"{Path(orig_name).stem}.pdf"
                exp = run_cli(
                    ["gdrive", "readonly", "export", gid_file, str(out_pdf), "--format", "pdf"],
                    account=acc,
                )
                if exp.returncode == 0 and out_pdf.exists() and out_pdf.stat().st_size > 100:
                    return out_pdf
                errors.append(f"{acc or 'default'} export: {(exp.stderr or exp.stdout).strip()[:120]}")
            else:
                ext = Path(orig_name).suffix
                if not ext and mime:
                    ext = mimetypes.guess_extension(mime) or ""
                out_file = job_dir / (orig_name if Path(orig_name).suffix else f"{orig_name}{ext}")
                dl = run_cli(
                    ["gdrive", "readonly", "download", gid_file, "--out", str(out_file)],
                    account=acc,
                )
                if dl.returncode == 0 and out_file.exists() and out_file.stat().st_size > 0:
                    return out_file
                errors.append(f"{acc or 'default'} download: {(dl.stderr or dl.stdout).strip()[:120]}")

        try:
            if gkind == "gdoc":
                out_pdf = job_dir / f"{base_name}.pdf"
                download_public_url(
                    f"https://docs.google.com/document/d/{gid_file}/export?format=pdf", out_pdf
                )
                if not is_html_login_or_error(out_pdf):
                    return out_pdf
            elif gkind == "gslides":
                out_pdf = job_dir / f"{base_name}.pdf"
                download_public_url(
                    f"https://docs.google.com/presentation/d/{gid_file}/export/pdf", out_pdf
                )
                if not is_html_login_or_error(out_pdf):
                    return out_pdf
            else:
                out_raw = download_public_url(
                    f"https://drive.google.com/uc?export=download&id={gid_file}",
                    job_dir / base_name,
                )
                if not is_html_login_or_error(out_raw):
                    return out_raw
        except Exception:
            pass

        raise RuntimeError(
            "Không tải được file Google Drive (tài khoản gdrive trên máy in chưa có quyền xem file; "
            "hãy bật quyền xem cho tài khoản máy trạm hoặc chia sẻ link). "
            + ("Chi tiết: " + " | ".join(errors) if errors else "")
        )

    if ref.lower().startswith(("http://", "https://")):
        parsed = urllib.parse.urlparse(ref)
        url_ext = Path(urllib.parse.unquote(parsed.path)).suffix.lower()
        if url_ext in {".pdf", *IMAGE_EXTS, *WORD_EXTS, *EXCEL_EXTS, *PPT_EXTS, *TEXT_EXTS}:
            return download_public_url(ref, job_dir / f"{base_name}{url_ext}")
        dl_path = download_public_url(ref, job_dir / base_name)
        if dl_path.suffix.lower() in {".html", ".htm", ""} and is_html_login_or_error(dl_path):
            out_pdf = job_dir / f"{base_name}.pdf"
            render_url_to_pdf(cfg, ref, out_pdf)
            return out_pdf
        return dl_path

    raise ValueError(f"Không tìm thấy file cục bộ và không nhận diện được URL nguồn: '{ref}'")


def find_browser_exe(cfg: dict[str, Any]) -> str:
    candidates = [
        cfg["tools"].get("edge_exe", ""),
        cfg["tools"].get("chrome_exe", ""),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for exe in candidates:
        if exe and Path(exe).is_file():
            return exe
    for bin_name in ("msedge", "chrome"):
        found = shutil.which(bin_name)
        if found:
            return found
    raise RuntimeError("Không tìm thấy Microsoft Edge hoặc Chrome để chuyển HTML/Text sang PDF")


def render_url_to_pdf(cfg: dict[str, Any], url_or_file_uri: str, out_pdf: Path) -> Path:
    browser = find_browser_exe(cfg)
    cmd = [
        browser,
        "--headless=new",
        "--disable-gpu",
        "--no-first-run",
        "--no-default-browser-check",
        "--no-pdf-header-footer",
        f"--print-to-pdf={out_pdf}",
        url_or_file_uri,
    ]
    proc = subprocess.run(
        cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=90
    )
    if not out_pdf.exists() or out_pdf.stat().st_size < 100:
        raise RuntimeError(f"Không render được PDF qua trình duyệt: {proc.stderr.strip()}")
    return out_pdf


def convert_to_pdf(cfg: dict[str, Any], src: Path, title: str, job_dir: Path) -> Path:
    """Convert any supported local file into a clean PDF for SumatraPDF."""
    ext = src.suffix.lower()

    if ext == ".pdf" or src.read_bytes()[:5] == b"%PDF-":
        if ext != ".pdf":
            pdf_copy = src.with_suffix(".pdf")
            shutil.copy2(src, pdf_copy)
            return pdf_copy
        return src

    out_pdf = job_dir / f"{src.stem}_converted.pdf"

    if ext in WORD_EXTS:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        word = None
        doc = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(str(src.resolve()), ReadOnly=True)
            doc.ExportAsFixedFormat(str(out_pdf.resolve()), 17)
            return out_pdf
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()

    if ext in EXCEL_EXTS:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            wb = excel.Workbooks.Open(str(src.resolve()), ReadOnly=True)
            for ws in wb.Worksheets:
                try:
                    ws.PageSetup.PaperSize = 9
                    ws.PageSetup.Zoom = False
                    ws.PageSetup.FitToPagesWide = 1
                    ws.PageSetup.FitToPagesTall = False
                except Exception:
                    pass
            wb.ExportAsFixedFormat(0, str(out_pdf.resolve()))
            return out_pdf
        finally:
            if wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()

    if ext in PPT_EXTS:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        ppt = None
        pres = None
        try:
            ppt = win32com.client.DispatchEx("PowerPoint.Application")
            pres = ppt.Presentations.Open(str(src.resolve()), WithWindow=False)
            pres.SaveAs(str(out_pdf.resolve()), 32)
            return out_pdf
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            if ppt is not None:
                try:
                    ppt.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()

    if ext in IMAGE_EXTS:
        from PIL import Image, ImageOps

        img = ImageOps.exif_transpose(Image.open(src))
        if img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            bg.paste(img, mask=img.split()[-1] if "A" in img.mode else None)
            img = bg
        else:
            img = img.convert("RGB")

        dpi = 300
        a4_w, a4_h = 2480, 3508
        page_w, page_h = (a4_h, a4_w) if img.width > img.height else (a4_w, a4_h)
        margin = int(10 * dpi / 25.4)
        max_w = page_w - 2 * margin
        max_h = page_h - 2 * margin
        scale = min(max_w / img.width, max_h / img.height, 1.0)
        new_size = (max(1, int(img.width * scale)), max(1, int(img.height * scale)))
        resized = img.resize(new_size, Image.Resampling.LANCZOS)

        canvas = Image.new("RGB", (page_w, page_h), (255, 255, 255))
        offset = ((page_w - new_size[0]) // 2, (page_h - new_size[1]) // 2)
        canvas.paste(resized, offset)
        canvas.save(out_pdf, "PDF", resolution=float(dpi))
        return out_pdf

    if ext in HTML_EXTS:
        return render_url_to_pdf(cfg, src.resolve().as_uri(), out_pdf)

    if ext in TEXT_EXTS or not ext:
        content = src.read_text(encoding="utf-8", errors="replace")
        html_path = job_dir / f"{src.stem}_render.html"
        safe_title = html.escape(title or src.name)
        safe_body = html.escape(content)
        html_doc = f"""<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8">
<title>{safe_title}</title>
<style>
  @page {{ size: A4; margin: 16mm; }}
  body {{ font-family: "Segoe UI", Arial, sans-serif; font-size: 11pt; line-height: 1.5; color: #111; }}
  h1 {{ font-size: 14pt; margin: 0 0 10px 0; border-bottom: 1px solid #888; padding-bottom: 6px; }}
  pre {{ white-space: pre-wrap; word-wrap: break-word; font-family: "Segoe UI", Arial, sans-serif; font-size: 11pt; margin: 0; }}
</style>
</head>
<body>
  <h1>{safe_title}</h1>
  <pre>{safe_body}</pre>
</body>
</html>"""
        html_path.write_text(html_doc, encoding="utf-8")
        return render_url_to_pdf(cfg, html_path.resolve().as_uri(), out_pdf)

    raise ValueError(f"Chưa hỗ trợ định dạng file '{ext}' ({src.name})")


def get_pdf_page_count(pdf_path: Path) -> int:
    from pypdf import PdfReader

    reader = PdfReader(str(pdf_path))
    return len(reader.pages)


def parse_print_settings(
    paper_size: str,
    print_mode: str,
    copies_raw: str,
    page_range: str,
    printer_cfg: dict[str, Any] | None = None,
) -> tuple[str, int, str]:
    """Build validated SumatraPDF -print-settings string and return (settings, copies, summary)."""
    p_cfg = printer_cfg or {"printer_id": "PRINTER", "default_paper": "A4", "duplex": True, "color": False}
    parts: list[str] = []

    p_key = (paper_size or p_cfg.get("default_paper", "A4")).strip().lower()
    p_val = PAPER_MAP.get(p_key, "A4")
    parts.append(f"paper={p_val}")

    mode_l = (print_mode or "1 mặt").strip().lower()
    if any(k in mode_l for k in ("2 mặt", "2 mat", "2-sided", "two-sided", "duplex")):
        if not p_cfg.get("duplex", True):
            raise ValueError(f"Máy in {p_cfg['printer_id']} không hỗ trợ in 2 mặt")
        if any(k in mode_l for k in ("ngắn", "ngan", "short")):
            duplex_flag = "duplexshort"
            duplex_label = "2 mặt (cạnh ngắn)"
        else:
            duplex_flag = "duplexlong"
            duplex_label = "2 mặt"
    else:
        duplex_flag = "simplex"
        duplex_label = "1 mặt"
    parts.append(duplex_flag)

    if not p_cfg.get("color", False) or any(
        k in mode_l for k in ("đen trắng", "den trang", "mono", "bw", "b&w")
    ):
        parts.append("monochrome")

    try:
        copies = int(float((copies_raw or "1").strip()))
    except ValueError as e:
        raise ValueError(f"Số bản in không hợp lệ: '{copies_raw}'") from e
    if copies < 1:
        raise ValueError(f"Số bản in phải >= 1 (nhận được {copies})")
    if copies > 1:
        parts.append(f"{copies}x")
        parts.append("collate")

    pr = (page_range or "All").strip()
    pr_l = pr.lower()
    page_label = "Tất cả trang"
    if pr_l in ("", "all", "tất cả", "tat ca", "*"):
        pass
    elif pr_l in ("odd", "lẻ", "le", "trang lẻ"):
        parts.append("odd")
        page_label = "Trang lẻ"
    elif pr_l in ("even", "chẵn", "chan", "trang chẵn"):
        parts.append("even")
        page_label = "Trang chẵn"
    else:
        cleaned = re.sub(r"\s+", "", pr)
        if not re.fullmatch(r"\d+(?:-\d+)?(?:,\d+(?:-\d+)?)*", cleaned):
            raise ValueError(f"Phạm vi trang không hợp lệ: '{page_range}' (VD hợp lệ: All, 1-3, 1,3,5)")
        parts.append(cleaned)
        page_label = f"Trang {cleaned}"

    parts.append("fit")
    parts.append("ignore-pdf-print-settings")

    summary = f"{p_val}, {duplex_label}, {copies} bản, {page_label}"
    return ",".join(parts), copies, summary


def send_pdf_to_printer(
    cfg: dict[str, Any],
    printer_sys_name: str,
    pdf_path: Path,
    print_settings: str,
    dry_run: bool = False,
) -> list[str]:
    sumatra = str(resolve_path(cfg["tools"]["sumatra_exe"]))
    cmd = [
        sumatra,
        "-print-to",
        printer_sys_name,
        "-print-settings",
        print_settings,
        "-silent",
        str(pdf_path.resolve()),
    ]
    if dry_run:
        return cmd

    proc = subprocess.run(
        cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180
    )
    if proc.returncode != 0:
        raise RuntimeError(
            f"SumatraPDF trả về mã lỗi {proc.returncode}: {proc.stderr.strip() or proc.stdout.strip()}"
        )
    return cmd


def log_history(cfg: dict[str, Any], record: dict[str, Any]) -> None:
    log_path = resolve_path(cfg["paths"]["history_log"])
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("a", encoding="utf-8") as f:
        f.write(json.dumps(record, ensure_ascii=False) + "\n")


def generate_test_page_pdf(cfg: dict[str, Any], printer_id: str, out_pdf: Path) -> Path:
    pinfo = cfg["printers"][printer_id]
    ts = now_str()
    html_path = out_pdf.with_suffix(".html")
    html_doc = f"""<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8">
<title>Phiếu kiểm tra in từ xa — Antigravity Print Hub</title>
<style>
  @page {{ size: A4; margin: 15mm; }}
  body {{ font-family: "Segoe UI", Arial, sans-serif; color: #111; margin: 0; }}
  .frame {{ border: 2px solid #000; padding: 18mm 14mm; min-height: 230mm; box-sizing: border-box; }}
  h1 {{ font-size: 18pt; margin: 0 0 6px 0; }}
  .sub {{ font-size: 10.5pt; color: #444; margin-bottom: 18px; }}
  table {{ width: 100%; border-collapse: collapse; margin: 14px 0 22px 0; }}
  th, td {{ border: 1px solid #444; padding: 8px 10px; text-align: left; font-size: 11pt; }}
  th {{ background: #eee; width: 36%; }}
  .ok {{ font-weight: bold; font-size: 12pt; border: 1.5px dashed #000; padding: 10px 14px; margin-top: 16px; }}
</style>
</head>
<body>
  <div class="frame">
    <h1>PHIẾU KIỂM TRA IN TỪ XA (ANTIGRAVITY)</h1>
    <div class="sub">Hệ thống SUBHUB Print_sub / CMMSCORE → Máy in cục bộ</div>
    <table>
      <tr><th>Mã máy in trên Hub</th><td><strong>{html.escape(printer_id)}</strong></td></tr>
      <tr><th>Tên máy in Windows</th><td>{html.escape(pinfo["system_name"])}</td></tr>
      <tr><th>Cổng kết nối</th><td>{html.escape(pinfo.get("port", ""))} ({html.escape(pinfo.get("host", os.environ.get("COMPUTERNAME", "")))})</td></tr>
      <tr><th>Khổ giấy chuẩn</th><td>A4 (210 × 297 mm) — {'In màu' if pinfo.get('color') else 'Đen trắng'} / {'Hỗ trợ in 2 mặt' if pinfo.get('duplex', True) else 'Chỉ in 1 mặt'}</td></tr>
      <tr><th>Thời gian tạo lệnh</th><td>{html.escape(ts)}</td></tr>
      <tr><th>SubHub Print_sub</th><td>{html.escape(cfg["subhub"]["spreadsheet_id"])}</td></tr>
      <tr><th>Master Hub CMMSCORE</th><td>{html.escape(cfg["master_hub"]["spreadsheet_id"])}</td></tr>
    </table>
    <div class="ok">
      ✓ Nếu khung viền đen xung quanh trang này đều 4 cạnh và tiếng Việt có dấu hiển thị sắc nét,
      hệ thống in từ xa qua Antigravity đã sẵn sàng vận hành.
    </div>
  </div>
</body>
</html>"""
    html_path.write_text(html_doc, encoding="utf-8")
    return render_url_to_pdf(cfg, html_path.resolve().as_uri(), out_pdf)


def cmd_status(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    health = get_printer_health(cfg, args.printer)
    if args.json:
        print(json.dumps(health, ensure_ascii=False, indent=2))
    else:
        status_str = "SẴN SÀNG (READY)" if health["ready"] else "CHƯA SẴN SÀNG"
        print(f"Máy in Hub:      {health['printer_id']}")
        print(f"Windows Printer: {health['system_name']} ({health['port']})")
        print(f"Trạng thái:      {status_str}")
        usb_txt = health.get("usb_present") if health.get("usb_present") is not None else "N/A (Mạng/Port)"
        print(f"Spooler:         {health.get('spooler')} | USB cắm: {usb_txt}")
        print(f"Khổ giấy mặc định DevMode: {'A4 (9)' if health.get('devmode_is_a4') else health.get('devmode_paper_code')}")
        print(f"Hàng đợi Windows: {health.get('queued_jobs', 0)} lệnh | SumatraPDF: {'OK' if health.get('sumatra_ok') else 'THIẾU'}")
        if health["issues"]:
            print("Cảnh báo / Lỗi:")
            for issue in health["issues"]:
                print(f"  - {issue}")
    return 0 if health["ready"] else 1


def cmd_printers(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    out: dict[str, Any] = {"subhub_printers": [], "master_printers": [], "local_windows_printers": []}

    # 1. SubHub Print_sub!R1:V20
    try:
        sub = cfg["subhub"]
        p = run_gsheets_cmd(
            cfg,
            ["readonly", "read", sub["spreadsheet_id"], f"{sub['sheet_name']}!R1:V20", "--json"],
            preferred_account=sub.get("gsheets_account"),
        )
        rows = json.loads(p.stdout)
        for r in rows[1:]:
            if r and str(r[0]).strip():
                padded = list(r) + [""] * max(0, 5 - len(r))
                out["subhub_printers"].append(
                    {
                        "printer_id": padded[0],
                        "location": padded[1],
                        "supported_sizes": padded[2],
                        "status": padded[3],
                        "notes": padded[4],
                    }
                )
    except Exception as e:
        out["subhub_error"] = str(e)

    # 2. Master Hub CMMSCORE!Printers
    try:
        mh = cfg["master_hub"]
        p = run_gsheets_cmd(
            cfg,
            ["readonly", "read", mh["spreadsheet_id"], f"{mh['printers_sheet']}!A1:K50", "--json"],
            preferred_account=mh.get("gsheets_account"),
        )
        rows = json.loads(p.stdout)
        for r in rows[1:]:
            if r and str(r[0]).strip():
                padded = list(r) + [""] * max(0, 11 - len(r))
                out["master_printers"].append(
                    {
                        "printer_id": padded[0],
                        "printer_name": padded[1],
                        "system_printer_name": padded[2],
                        "location": padded[3],
                        "ip_or_port": padded[4],
                        "supported_paper": padded[5],
                        "duplex_support": padded[6],
                        "print_host": padded[7],
                        "status": padded[8],
                    }
                )
    except Exception as e:
        out["master_error"] = str(e)

    # 3. Local Windows printers
    out["local_windows_printers"] = list_windows_printers()

    if args.json:
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return 0

    print("=== MÁY IN TRÊN SUBHUB (Print_sub!R:V) ===")
    if out.get("subhub_error"):
        print(f"  [Lỗi] {out['subhub_error']}")
    for pr in out["subhub_printers"]:
        print(f"  - {pr['printer_id']:<18} | {pr['status']:<7} | {pr['location']} | {pr['supported_sizes']} | {pr['notes']}")

    print("\n=== MÁY IN TRÊN HUB CHÍNH CMMSCORE (Printers) ===")
    if out.get("master_error"):
        print(f"  [Lỗi] {out['master_error']}")
    for pr in out["master_printers"]:
        print(f"  - {pr['printer_id']:<18} | {pr['status']:<7} | {pr['system_printer_name']} ({pr['ip_or_port']}) @ {pr['print_host']}")

    print("\n=== MÁY IN CỤC BỘ TRÊN WINDOWS HIỆN TẠI ===")
    for pr in out["local_windows_printers"]:
        print(f"  - {pr.get('Name')} | Port: {pr.get('PortName')} | Status: {pr.get('PrinterStatus')}")
    return 0


def cmd_list(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    jobs = read_hub_jobs(cfg, hub=args.hub)
    target_printer = None if args.all_printers else (args.printer or cfg.get("default_printer_id"))
    filtered = []
    for j in jobs:
        if target_printer and j["target_printer"] != target_printer:
            continue
        if not args.all and j["hub_sync_status"] != "PENDING":
            continue
        filtered.append(j)

    if args.json:
        print(json.dumps(filtered, ensure_ascii=False, indent=2))
        return 0

    hub_label = "Print_sub (SubHub)" if args.hub == "subhub" else "Print_Hub (CMMSCORE)"
    if not filtered:
        scope = "tất cả" if args.all else "PENDING"
        pr_label = target_printer or "mọi máy in"
        print(f"Không có lệnh in ({scope}) nào cho {pr_label} trên {hub_label}.")
        return 0

    print(f"Tìm thấy {len(filtered)} lệnh in trên {hub_label}:")
    for j in filtered:
        print(
            f"  Row {j['row']:>3} | {j['job_id']} | {j['target_printer']} | "
            f"Sync={j['hub_sync_status']} Print={j['print_status'] or '-'} | "
            f"{j['paper_size']}, {j['print_mode']}, {j['copies_raw']} bản, trang={j['page_range']} | "
            f"{j['document_title']} -> {j['source_ref']}"
        )
    return 0


def cmd_submit(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    source_ref = (args.source or "").strip()
    if not source_ref:
        print("Cần cung cấp link Google Drive / Docs / Sheets / URL tài liệu cần in.", file=sys.stderr)
        return 1

    # Validate print settings syntax before writing to Hub
    _, copies, summary = parse_print_settings(args.paper, args.mode, str(args.copies), args.pages)

    printer_id = (args.printer or cfg.get("default_printer_id") or "PRN-BROTHER-USB").strip()
    source_type = detect_source_type(source_ref, args.source_type)
    title = args.title
    if not title:
        if source_ref.lower().startswith(("http://", "https://")):
            url_name = Path(urllib.parse.unquote(urllib.parse.urlparse(source_ref).path)).name
            title = url_name if url_name and url_name.lower() not in {"view", "edit", "preview", "export", "uc"} else "Tài liệu in từ xa"
        else:
            title = Path(source_ref).name or "Tài liệu in từ xa"

    job_id = args.job_id or f"PRT-SUB-{dt.datetime.now().strftime('%Y%m%d-%H%M%S')}"
    requester = args.requested_by or default_requester(cfg)
    status_val = "SKIP" if args.draft else "PENDING"
    host = os.environ.get("COMPUTERNAME", "REMOTE-PC")
    note = args.note or f"Gửi lệnh từ xa từ máy {host} ({summary})"

    targets = []
    if args.hub in ("subhub", "both") or args.also_master:
        if args.hub != "master" or args.also_master:
            targets.append("subhub")
    if args.hub in ("master", "both") or args.also_master:
        if "master" not in targets:
            targets.append("master")

    res = {
        "job_id": job_id,
        "targets": targets,
        "printer_id": printer_id,
        "source_type": source_type,
        "source_ref": source_ref,
        "title": title,
        "summary": summary,
        "requested_by": requester,
        "status": status_val,
        "dry_run": args.dry_run,
    }

    if not args.dry_run:
        if "subhub" in targets:
            append_subhub_job(
                cfg=cfg,
                job_id=job_id,
                source_type=source_type,
                source_ref=source_ref,
                title=title,
                printer_id=printer_id,
                paper_size=args.paper,
                print_mode=args.mode,
                copies=copies,
                page_range=args.pages,
                priority=args.priority,
                requested_by=requester,
                hub_sync_status=status_val,
                print_status="",
                print_note=note,
            )
        if "master" in targets:
            append_master_print_hub_job(
                cfg=cfg,
                job_id=job_id,
                source_hub_id=cfg["subhub"].get("source_hub_id", f"remote_{host}"),
                source_type=source_type,
                source_ref=source_ref,
                title=title,
                printer_id=printer_id,
                paper_size=args.paper,
                print_mode=args.mode,
                copies=copies,
                page_range=args.pages,
                priority=args.priority,
                requested_by=requester,
                print_status=status_val,
                print_note=note,
                sync_status="SYNCED" if "subhub" in targets else status_val,
            )

    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        prefix = "[DRY-RUN] " if args.dry_run else "[SUBMITTED] "
        print(f"{prefix}{job_id} -> {', '.join(targets)} | Máy in: {printer_id} | {summary} | Trạng thái: {status_val}")
        print(f"   Tài liệu: {title} ({source_type})")
        print(f"   Nguồn:    {source_ref}")
    return 0


def cmd_register_printer(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    pid = args.printer_id.strip()
    sys_name = args.system_name.strip()
    location = args.location.strip()
    port = args.port.strip()
    papers = args.papers.strip()
    duplex_txt = "Có" if args.duplex else "Không"
    host = args.host or os.environ.get("COMPUTERNAME", "WINDOWS-PC")
    notes = args.notes or f"{sys_name} ({port}) - Đăng ký qua Antigravity Remote Print Hub"
    ts = now_str()

    # 1. SubHub Print_sub!R2:V20 (update if exists, else first empty row)
    sub = cfg["subhub"]
    p = run_gsheets_cmd(
        cfg,
        ["readonly", "read", sub["spreadsheet_id"], f"{sub['sheet_name']}!R1:V20", "--json"],
        preferred_account=sub.get("gsheets_account"),
    )
    rows = json.loads(p.stdout)
    target_sub_row = None
    first_empty = None
    for idx in range(2, 21):
        row_vals = rows[idx - 1] if idx - 1 < len(rows) else []
        existing_id = str(row_vals[0]).strip() if row_vals else ""
        if existing_id.lower() == pid.lower():
            target_sub_row = idx
            break
        if not existing_id and first_empty is None:
            first_empty = idx
    target_sub_row = target_sub_row or first_empty
    if not target_sub_row:
        raise RuntimeError("Danh mục máy in Print_sub!R2:R20 đã đầy (20 dòng).")

    if not args.dry_run:
        gsheets_batch_ops(
            cfg,
            sub["spreadsheet_id"],
            [
                {
                    "op": "write",
                    "range": f"{sub['sheet_name']}!R{target_sub_row}:V{target_sub_row}",
                    "data": [[pid, location, papers, "ONLINE", notes]],
                }
            ],
            preferred_account=sub.get("gsheets_account"),
        )

    # 2. Master Hub CMMSCORE!Printers (best effort if user has write access)
    master_result = "SKIPPED"
    if not args.subhub_only:
        try:
            mh = cfg["master_hub"]
            mp = run_gsheets_cmd(
                cfg,
                ["readonly", "read", mh["spreadsheet_id"], f"{mh['printers_sheet']}!A1:K100", "--json"],
                preferred_account=mh.get("gsheets_account"),
            )
            mrows = json.loads(mp.stdout)
            m_row = None
            for idx, r in enumerate(mrows[1:], start=2):
                if r and str(r[0]).strip().lower() == pid.lower():
                    m_row = idx
                    break
            if m_row is None:
                m_row = len(mrows) + 1
            if not args.dry_run:
                gsheets_batch_ops(
                    cfg,
                    mh["spreadsheet_id"],
                    [
                        {
                            "op": "write",
                            "range": f"{mh['printers_sheet']}!A{m_row}:K{m_row}",
                            "data": [
                                [
                                    pid,
                                    args.display_name or sys_name,
                                    sys_name,
                                    location,
                                    port,
                                    papers,
                                    duplex_txt,
                                    host,
                                    "ONLINE",
                                    notes,
                                    ts,
                                ]
                            ],
                        }
                    ],
                    preferred_account=mh.get("gsheets_account"),
                )
            master_result = f"Printers!A{m_row}:K{m_row}"
        except Exception as e:
            master_result = f"WARN (không ghi được Master Hub): {e}"

    prefix = "[DRY-RUN] " if args.dry_run else "[REGISTERED] "
    print(f"{prefix}{pid} ({sys_name}) -> SubHub Print_sub!R{target_sub_row}:V{target_sub_row} | Master: {master_result}")
    return 0


def execute_single_job(
    cfg: dict[str, Any],
    job: dict[str, Any],
    dry_run: bool,
    force: bool,
    update_sheet: bool,
) -> dict[str, Any]:
    printer_id = job["target_printer"] or cfg.get("default_printer_id", "")
    printers = cfg.get("printers") or {}
    if printer_id not in printers:
        raise ValueError(
            f"Mã máy in '{printer_id}' không thuộc PC này (PC này chỉ cấu hình: {', '.join(printers) or '(chưa có)'})"
        )
    pinfo = printers[printer_id]

    if job["print_status"] == "PRINTED" and not force:
        raise ValueError(f"Lệnh {job['job_id']} đã có print_status=PRINTED (thêm --force nếu muốn in lại)")

    health = get_printer_health(cfg, printer_id)
    if not health["ready"]:
        raise RuntimeError("Máy in chưa sẵn sàng: " + "; ".join(health["issues"]))

    settings, copies, summary = parse_print_settings(
        job["paper_size"], job["print_mode"], job["copies_raw"], job["page_range"], pinfo
    )

    max_copies = cfg["safety"]["max_copies_without_force"]
    if copies > max_copies and not force:
        raise ValueError(
            f"Số bản in ({copies}) vượt ngưỡng an toàn ({max_copies} bản). Xác nhận với người dùng và chạy lại kèm --force."
        )

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    job_dir = resolve_path(cfg["paths"]["jobs_dir"]) / f"{stamp}_{sanitize_filename(job['job_id'], 'job')}"
    job_dir.mkdir(parents=True, exist_ok=True)

    src_file = fetch_source_file(
        cfg, job["source_ref"], job["data_source_type"], job["document_title"], job_dir
    )
    pdf_file = convert_to_pdf(cfg, src_file, job["document_title"], job_dir)
    page_count = get_pdf_page_count(pdf_file)

    max_pages = cfg["safety"]["max_pages_without_force"]
    if page_count * copies > max_pages and not force:
        raise ValueError(
            f"Tổng số trang in dự kiến ({page_count} trang × {copies} bản = {page_count * copies}) "
            f"vượt ngưỡng an toàn ({max_pages}). Xác nhận với người dùng và chạy lại kèm --force."
        )

    cmd = send_pdf_to_printer(cfg, pinfo["system_name"], pdf_file, settings, dry_run=dry_run)
    host_name = pinfo.get("host") or os.environ.get("COMPUTERNAME", "")
    note = (
        f"[DRY-RUN] Sẵn sàng in {page_count} trang ({summary}) từ {pdf_file.name} trên {printer_id}"
        if dry_run
        else f"Đã gửi in {page_count} trang ({summary}) tới {pinfo['system_name']} [{host_name}]"
    )

    if update_sheet and not dry_run and job.get("row"):
        update_hub_job_status(cfg, job.get("hub", "subhub"), job["row"], "SYNCED", "PRINTED", note)

    outcome = {
        "timestamp": now_str(),
        "hub": job.get("hub", "subhub"),
        "job_id": job["job_id"],
        "row": job.get("row"),
        "printer_id": printer_id,
        "system_name": pinfo["system_name"],
        "title": job["document_title"],
        "source_ref": job["source_ref"],
        "pdf_path": str(pdf_file),
        "pages": page_count,
        "copies": copies,
        "print_settings": settings,
        "summary": summary,
        "command": cmd,
        "dry_run": dry_run,
        "status": "DRY_RUN_OK" if dry_run else "PRINTED",
        "note": note,
    }
    log_history(cfg, outcome)
    return outcome


def cmd_run(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    jobs = read_hub_jobs(cfg, hub=args.hub)
    target_printer = args.printer or cfg.get("default_printer_id")

    if args.job_id:
        selected = [j for j in jobs if j["job_id"].lower() == args.job_id.strip().lower()]
        if not selected:
            print(f"Không tìm thấy job_id '{args.job_id}' trên hub '{args.hub}'.", file=sys.stderr)
            return 1
    else:
        selected = [
            j
            for j in jobs
            if j["target_printer"] == target_printer and j["hub_sync_status"] == "PENDING"
        ]

    if not selected:
        print(f"Không có lệnh in PENDING nào cho máy in {target_printer} trên hub '{args.hub}'.")
        return 0

    results = []
    any_error = False
    for job in selected:
        try:
            res = execute_single_job(
                cfg,
                job,
                dry_run=args.dry_run,
                force=args.force,
                update_sheet=not args.no_sheet_update,
            )
            results.append(res)
        except Exception as e:
            any_error = True
            err_msg = f"Lỗi in: {e}"
            if not args.dry_run and not args.no_sheet_update and job.get("row"):
                try:
                    update_hub_job_status(cfg, args.hub, job["row"], "ERROR", "ERROR", err_msg[:450])
                except Exception as sheet_err:
                    err_msg += f" | (Không ghi được lỗi lên Sheet: {sheet_err})"
            err_rec = {
                "timestamp": now_str(),
                "hub": args.hub,
                "job_id": job["job_id"],
                "row": job.get("row"),
                "printer_id": job["target_printer"],
                "status": "ERROR",
                "error": err_msg,
            }
            log_history(cfg, err_rec)
            results.append(err_rec)

    if args.json:
        print(json.dumps(results, ensure_ascii=False, indent=2))
    else:
        for r in results:
            if r["status"] == "ERROR":
                print(f"[ERROR] {r['job_id']} (row {r.get('row')}): {r['error']}")
            else:
                print(f"[{r['status']}] {r['job_id']} (row {r.get('row')}): {r['note']}")
                if r.get("dry_run"):
                    print(f"   PDF: {r['pdf_path']}")
                    print(f"   CMD: {r['command']}")
    return 1 if any_error else 0


def cmd_print_file(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    printer_id = args.printer or cfg.get("default_printer_id")
    job_id = args.job_id or f"PRT-DIRECT-{dt.datetime.now().strftime('%Y%m%d-%H%M%S')}"
    source_type = "Text" if args.text is not None else detect_source_type(args.source or "", args.source_type)
    source_ref = args.text if args.text is not None else args.source
    if not source_ref:
        print("Cần cung cấp đường dẫn/URL nguồn hoặc --text.", file=sys.stderr)
        return 1

    if args.title:
        title = args.title
    elif args.text is not None:
        title = "Văn bản in nhanh"
    elif source_ref.lower().startswith(("http://", "https://")):
        url_name = Path(urllib.parse.unquote(urllib.parse.urlparse(source_ref).path)).name
        title = url_name if url_name and url_name.lower() not in {"view", "edit", "preview", "export", "uc"} else "Tài liệu in từ xa"
    else:
        title = Path(source_ref).name or "Tài liệu in từ xa"

    job = {
        "hub": "subhub",
        "row": None,
        "job_id": job_id,
        "data_source_type": source_type,
        "source_ref": source_ref,
        "document_title": title,
        "target_printer": printer_id,
        "paper_size": args.paper,
        "print_mode": args.mode,
        "copies_raw": str(args.copies),
        "page_range": args.pages,
        "print_status": "",
    }
    res = execute_single_job(
        cfg, job, dry_run=args.dry_run, force=args.force, update_sheet=False
    )
    if args.log_to_hub and not args.dry_run:
        append_subhub_job(
            cfg=cfg,
            job_id=job_id,
            source_type=source_type,
            source_ref=source_ref[:500],
            title=title,
            printer_id=printer_id,
            paper_size=args.paper,
            print_mode=args.mode,
            copies=res["copies"],
            page_range=args.pages,
            priority="🟡 Bình thường",
            requested_by=args.requested_by or default_requester(cfg),
            hub_sync_status="SYNCED",
            print_status="PRINTED",
            print_note=res["note"],
        )

    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"[{res['status']}] {res['job_id']}: {res['note']}")
        if res.get("dry_run"):
            print(f"   PDF: {res['pdf_path']}")
            print(f"   CMD: {res['command']}")
    return 0


def cmd_test_page(cfg: dict[str, Any], args: argparse.Namespace) -> int:
    printer_id = args.printer or cfg.get("default_printer_id")
    health = get_printer_health(cfg, printer_id)
    if not health["ready"]:
        print("Máy in chưa sẵn sàng: " + "; ".join(health["issues"]), file=sys.stderr)
        return 1

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    job_dir = resolve_path(cfg["paths"]["jobs_dir"]) / f"{stamp}_TEST_PAGE"
    job_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = generate_test_page_pdf(cfg, printer_id, job_dir / "test_page_A4.pdf")
    pages = get_pdf_page_count(pdf_path)
    pinfo = cfg["printers"][printer_id]
    settings, _, summary = parse_print_settings("A4", "1 mặt - Đen trắng", "1", "All", pinfo)
    cmd = send_pdf_to_printer(cfg, pinfo["system_name"], pdf_path, settings, dry_run=args.dry_run)

    res = {
        "status": "DRY_RUN_OK" if args.dry_run else "PRINTED",
        "printer_id": printer_id,
        "system_name": pinfo["system_name"],
        "pdf_path": str(pdf_path),
        "pages": pages,
        "summary": summary,
        "command": cmd,
    }
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"[{res['status']}] Trang in thử A4 ({pages} trang) -> {pinfo['system_name']}")
        print(f"   PDF: {pdf_path}")
        if args.dry_run:
            print(f"   CMD: {cmd}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Antigravity Remote Print Hub (SUBHUB Print_sub & CMMSCORE)")
    sub = p.add_subparsers(dest="command", required=True)

    p_st = sub.add_parser("status", help="Kiểm tra trạng thái máy in cục bộ")
    p_st.add_argument("--printer", default=None, help="Mã máy in Hub")
    p_st.add_argument("--json", action="store_true")

    p_pr = sub.add_parser("printers", help="Xem danh mục máy in trên Print_sub, CMMSCORE và Windows")
    p_pr.add_argument("--json", action="store_true")

    p_ls = sub.add_parser("list", help="Xem danh sách lệnh in trên Hub")
    p_ls.add_argument("--hub", choices=["subhub", "master"], default="subhub", help="Chọn SubHub Print_sub hoặc Master Print_Hub")
    p_ls.add_argument("--printer", default=None, help="Lọc theo mã máy in")
    p_ls.add_argument("--all-printers", action="store_true", help="Hiện mọi máy in")
    p_ls.add_argument("--all", action="store_true", help="Hiện cả các dòng không phải PENDING")
    p_ls.add_argument("--json", action="store_true")

    p_sub = sub.add_parser("submit", help="Gửi lệnh in từ xa từ máy bất kỳ lên SubHub Print_sub / CMMSCORE")
    p_sub.add_argument("source", help="Link Google Drive / Docs / Sheets / Slides / URL tài liệu cần in")
    p_sub.add_argument("--hub", choices=["subhub", "master", "both"], default="subhub", help="Đích gửi lệnh (mặc định: subhub)")
    p_sub.add_argument("--also-master", action="store_true", help="Ghi đồng thời lên cả Hub Chính CMMSCORE!Print_Hub")
    p_sub.add_argument("--printer", default=None, help="Mã máy in đích (mặc định: PRN-BROTHER-USB)")
    p_sub.add_argument("--title", default=None, help="Tên file / tiêu đề in")
    p_sub.add_argument("--source-type", default="auto", help="Loại nguồn dữ liệu (mặc định: tự nhận diện)")
    p_sub.add_argument("--paper", default="A4")
    p_sub.add_argument("--mode", default="1 mặt - Đen trắng")
    p_sub.add_argument("--copies", type=int, default=1)
    p_sub.add_argument("--pages", default="All")
    p_sub.add_argument("--priority", default="🟡 Bình thường")
    p_sub.add_argument("--requested-by", default=None)
    p_sub.add_argument("--job-id", default=None)
    p_sub.add_argument("--note", default=None)
    p_sub.add_argument("--draft", action="store_true", help="Lưu dạng nháp (SKIP) thay vì PENDING")
    p_sub.add_argument("--dry-run", action="store_true", help="Kiểm tra tham số, không ghi lên Sheet")
    p_sub.add_argument("--json", action="store_true")

    p_run = sub.add_parser("run", help="Thực thi các lệnh in PENDING trên Hub cho máy in cục bộ")
    p_run.add_argument("--hub", choices=["subhub", "master"], default="subhub")
    p_run.add_argument("--job-id", default=None, help="Chỉ in 1 job_id cụ thể")
    p_run.add_argument("--printer", default=None, help="Mã máy in đích")
    p_run.add_argument("--dry-run", action="store_true", help="Tải + chuyển PDF + kiểm tra nhưng KHÔNG in ra giấy")
    p_run.add_argument("--force", action="store_true", help="Cho phép in lại hoặc vượt ngưỡng an toàn")
    p_run.add_argument("--no-sheet-update", action="store_true", help="Không ghi ngược trạng thái lên Google Sheet")
    p_run.add_argument("--json", action="store_true")

    p_pf = sub.add_parser("print-file", help="In trực tiếp 1 file cục bộ, URL, link Drive/Docs/Sheets hoặc văn bản")
    p_pf.add_argument("source", nargs="?", default=None, help="Đường dẫn file hoặc URL")
    p_pf.add_argument("--text", default=None, help="Nội dung văn bản in trực tiếp")
    p_pf.add_argument("--source-type", default="auto", help="Loại nguồn ghi log")
    p_pf.add_argument("--title", default=None, help="Tiêu đề tài liệu")
    p_pf.add_argument("--job-id", default=None)
    p_pf.add_argument("--printer", default=None)
    p_pf.add_argument("--paper", default="A4")
    p_pf.add_argument("--mode", default="1 mặt - Đen trắng")
    p_pf.add_argument("--copies", type=int, default=1)
    p_pf.add_argument("--pages", default="All")
    p_pf.add_argument("--requested-by", default=None)
    p_pf.add_argument("--log-to-hub", action="store_true", help="Ghi thêm 1 dòng lịch sử vào Print_sub")
    p_pf.add_argument("--dry-run", action="store_true")
    p_pf.add_argument("--force", action="store_true")
    p_pf.add_argument("--json", action="store_true")

    p_reg = sub.add_parser("register-printer", help="Đăng ký máy in của PC này lên Print_sub và CMMSCORE!Printers")
    p_reg.add_argument("--printer-id", required=True, help="Mã máy in mới (VD: PRN-VP-02)")
    p_reg.add_argument("--system-name", required=True, help="Tên máy in trong Windows")
    p_reg.add_argument("--display-name", default=None, help="Tên hiển thị trên CMMSCORE!Printers")
    p_reg.add_argument("--location", required=True, help="Vị trí / khu vực đặt máy in")
    p_reg.add_argument("--port", default="USB001", help="Cổng / IP (VD: USB001 hoặc 192.168.1.50)")
    p_reg.add_argument("--papers", default="A4, A5", help="Khổ giấy hỗ trợ")
    p_reg.add_argument("--duplex", action="store_true", help="Đánh dấu có hỗ trợ in 2 mặt")
    p_reg.add_argument("--host", default=None, help="Tên máy chủ in (mặc định: COMPUTERNAME)")
    p_reg.add_argument("--notes", default=None, help="Ghi chú")
    p_reg.add_argument("--subhub-only", action="store_true", help="Chỉ đăng ký trên SubHub Print_sub")
    p_reg.add_argument("--dry-run", action="store_true")

    p_tp = sub.add_parser("test-page", help="Tạo và in 1 trang thử nghiệm A4")
    p_tp.add_argument("--printer", default=None)
    p_tp.add_argument("--dry-run", action="store_true")
    p_tp.add_argument("--json", action="store_true")

    return p


def main() -> int:
    cfg = load_config()
    args = build_parser().parse_args()
    if args.command == "status":
        return cmd_status(cfg, args)
    if args.command == "printers":
        return cmd_printers(cfg, args)
    if args.command == "list":
        return cmd_list(cfg, args)
    if args.command == "submit":
        return cmd_submit(cfg, args)
    if args.command == "run":
        return cmd_run(cfg, args)
    if args.command == "print-file":
        return cmd_print_file(cfg, args)
    if args.command == "register-printer":
        return cmd_register_printer(cfg, args)
    if args.command == "test-page":
        return cmd_test_page(cfg, args)
    return 1


if __name__ == "__main__":
    sys.exit(main())
