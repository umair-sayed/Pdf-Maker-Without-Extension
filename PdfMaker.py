# dms_convert_service.py
# Windows Service to detect extensionless Office files by signature and export to PDF (A4 for PPT/XLS/CSV)
# Tested with: Windows Server 2022 + Office 2013 (32/64-bit COM)

import os
import sys
import time
import traceback
import zipfile
import shutil
import logging
# import smtplib               
# from email.mime.text import MIMEText 
from contextlib import contextmanager

# External deps
import win32service
import win32serviceutil
import win32event
import servicemanager
import pythoncom

# pip install olefile
import olefile

# ---------------------------
# CONFIG – EDIT THESE
# ---------------------------
WATCH_DIR = r"D:\store506"  # Folder where extensionless files land
LOG_DIR = r"D:\dms_logs"    # Folder for logs
SCAN_INTERVAL_SECONDS = 15  # Poll interval
SUMMARY_ROLLUP_EVERY_N_SCANS = 20  # Write summary every N scans

# ENABLE_EMAIL_ALERT = False
# SMTP_HOST = "smtp.example.com"
# SMTP_PORT = 587
# SMTP_USER = "alert@example.com"
# SMTP_PASS = "********"
# ALERT_FROM = "alert@example.com"
# ALERT_TO = ["you@example.com"]

# ---------------------------
# CONST PATHS (auto)
# ---------------------------
os.makedirs(LOG_DIR, exist_ok=True)
RUN_LOG = os.path.join(LOG_DIR, "conversion.log")
FAIL_LOG = os.path.join(LOG_DIR, "non_converted_files.log")
SUMMARY_LOG = os.path.join(LOG_DIR, "summary.log")
PID_FILE = os.path.join(LOG_DIR, "service_runtime.pid")

# ---------------------------
# LOGGING
# ---------------------------
logger = logging.getLogger("DMSConvertService")
logger.setLevel(logging.INFO)
fh = logging.FileHandler(RUN_LOG, encoding="utf-8")
fh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s: %(message)s"))
logger.addHandler(fh)

# counters for summary
stats = {
    "scans": 0,
    "seen": 0,
    "converted": 0,
    "errors": 0
}

# ---------------------------
# UTILS
# ---------------------------
def write_fail_line(path, reason):
    with open(FAIL_LOG, "a", encoding="utf-8") as f:
        f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} | {path} | {reason}\n")

def write_summary():
    with open(SUMMARY_LOG, "a", encoding="utf-8") as f:
        f.write(
            f"{time.strftime('%Y-%m-%d %H:%M:%S')} | "
            f"Scans={stats['scans']}, "
            f"Files Seen={stats['seen']}, "
            f"Converted={stats['converted']}, "
            f"Errors={stats['errors']}\n"
        )

# def send_alert(subject, body):
#     if not ENABLE_EMAIL_ALERT:
#         return
#     try:
#         msg = MIMEText(body)
#         msg["Subject"] = subject
#         msg["From"] = ALERT_FROM
#         msg["To"] = ", ".join(ALERT_TO)
#         with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=15) as s:
#             s.starttls()
#             s.login(SMTP_USER, SMTP_PASS)
#             s.sendmail(ALERT_FROM, ALERT_TO, msg.as_string())
#     except Exception:
#         logger.exception("Failed to send alert email")

def is_extensionless(path):
    base = os.path.basename(path)
    return ("." not in base) and os.path.isfile(path)

# ---------------------------
# FILE TYPE DETECTION (SIGNATURES)
# ---------------------------
CFB_SIG = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"  # OLE2 compound file

def detect_office_openxml(unext_path):
    try:
        if not zipfile.is_zipfile(unext_path):
            return None
        with zipfile.ZipFile(unext_path, "r") as zf:
            with zf.open("[Content_Types].xml") as ct:
                data = ct.read().decode("utf-8", errors="ignore")
                if "wordprocessingml.document.main+xml" in data:
                    return "docx"
                if "spreadsheetml.sheet.main+xml" in data:
                    return "xlsx"
                if "presentationml.presentation.main+xml" in data:
                    return "pptx"
        return None
    except Exception:
        return None

def detect_office_ole(unext_path):
    try:
        with open(unext_path, "rb") as f:
            if f.read(8) != CFB_SIG:
                return None
        if olefile.isOleFile(unext_path):
            with olefile.OleFileIO(unext_path) as ole:
                streams = set(ole.listdir(streams=True))
                flat = {"/".join(p) for p in streams}
                if any(s.endswith("WordDocument") for s in flat):
                    return "doc"
                if any("Workbook" in s or s.endswith("Book") for s in flat):
                    return "xls"
                if any("PowerPoint Document" in s for s in flat):
                    return "ppt"
    except Exception:
        return None
    return None

def looks_like_csv(unext_path, sample_bytes=4096):
    try:
        with open(unext_path, "rb") as f:
            raw = f.read(sample_bytes)
            if b"\x00" in raw:
                return False
            txt = raw.decode("utf-8", errors="ignore")
            if ("\n" in txt or "\r" in txt) and ("," in txt or "\t" in txt or ";"):
                lowered = txt.strip().lower()
                if not lowered.startswith("<!doctype") and not lowered.startswith("<?xml"):
                    return True
    except Exception:
        pass
    return False

def detect_type_by_signature(unext_path):
    t = detect_office_openxml(unext_path)
    if t: return t
    t = detect_office_ole(unext_path)
    if t: return t
    if looks_like_csv(unext_path):
        return "csv"
    return None

# ---------------------------
# COM HELPERS
# ---------------------------
@contextmanager
def word_app():
    pythoncom.CoInitialize()
    import win32com.client as win32
    app = win32.gencache.EnsureDispatch("Word.Application")
    app.Visible = False
    try:
        yield app
    finally:
        try: app.Quit(False)
        except Exception: pass
        pythoncom.CoUninitialize()

@contextmanager
def excel_app():
    pythoncom.CoInitialize()
    import win32com.client as win32
    app = win32.gencache.EnsureDispatch("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    try:
        yield app
    finally:
        try: app.Quit()
        except Exception: pass
        pythoncom.CoUninitialize()

@contextmanager
def ppt_app():
    pythoncom.CoInitialize()
    import win32com.client as win32
    app = win32.gencache.EnsureDispatch("PowerPoint.Application")
    app.Visible = True
    try:
        yield app
    finally:
        try: app.Quit()
        except Exception: pass
        pythoncom.CoUninitialize()

# ---------------------------
# EXPORTERS
# ---------------------------
def export_word_to_pdf(src_path, out_pdf_path):
    with word_app() as app:
        doc = None
        try:
            doc = app.Documents.Open(src_path, ReadOnly=True)
            doc.ExportAsFixedFormat(out_pdf_path, 17)
        finally:
            if doc: doc.Close(False)

def export_excel_to_pdf(src_path, out_pdf_path, is_csv=False):
    with excel_app() as app:
        wb = None
        try:
            wb = app.Workbooks.Open(src_path)
            for sh in wb.Worksheets:
                ps = sh.PageSetup
                ps.PaperSize = 9
                ps.Zoom = False
                ps.FitToPagesWide = 1
                ps.FitToPagesTall = False
            wb.ExportAsFixedFormat(0, out_pdf_path)
        finally:
            if wb: wb.Close(False)

def export_ppt_to_pdf(src_path, out_pdf_path):
    with ppt_app() as app:
        pres = None
        try:
            pres = app.Presentations.Open(src_path, WithWindow=False)
            pres.PageSetup.SlideWidth = 595
            pres.PageSetup.SlideHeight = 842
            pres.ExportAsFixedFormat(out_pdf_path, 2, 1)
        finally:
            if pres: pres.Close()

def convert_file(unext_path, ftype):
    base = os.path.splitext(unext_path)[0]
    tmp_pdf = base + ".__tmp__.pdf"
    try:
        if os.path.exists(tmp_pdf): os.remove(tmp_pdf)
    except Exception: pass
    logger.info(f"-- {os.path.basename(unext_path)} file found (detected: {ftype})")
    logger.info(f"-- converting it into pdf format.")
    try:
        if ftype in ("doc", "docx"):
            export_word_to_pdf(unext_path, tmp_pdf)
        elif ftype in ("xls", "xlsx"):
            export_excel_to_pdf(unext_path, tmp_pdf, is_csv=False)
        elif ftype in ("ppt", "pptx"):
            export_ppt_to_pdf(unext_path, tmp_pdf)
        elif ftype == "csv":
            export_excel_to_pdf(unext_path, tmp_pdf, is_csv=True)
        else:
            raise RuntimeError(f"Unsupported type for conversion: {ftype}")
        backup_old = unext_path + ".__old__"
        try:
            os.replace(unext_path, backup_old)
            os.replace(tmp_pdf, unext_path)
            os.remove(backup_old)
        except Exception:
            if os.path.exists(tmp_pdf): os.remove(tmp_pdf)
            raise
        logger.info(f"-- file converted successfully.")
        stats["converted"] += 1
        return True
    except Exception as e:
        stats["errors"] += 1
        reason = f"Conversion failed: {e}"
        logger.error(reason)
        write_fail_line(unext_path, reason)
        if os.path.exists(tmp_pdf):
            try: os.remove(tmp_pdf)
            except Exception: pass
        return False

# ---------------------------
# MAIN SCAN LOOP
# ---------------------------
def scan_once():
    stats["scans"] += 1
    for root, _, files in os.walk(WATCH_DIR):
        for name in files:
            full = os.path.join(root, name)
            if not is_extensionless(full):
                continue
            if name.endswith(".__tmp__.pdf") or name.endswith(".__old__"):
                continue
            stats["seen"] += 1
            try:
                ftype = detect_type_by_signature(full)
                if ftype in ("doc", "docx", "xls", "xlsx", "ppt", "pptx", "csv"):
                    convert_file(full, ftype)
                else:
                    write_fail_line(full, "Unrecognized or unsupported signature")
            except Exception as e:
                stats["errors"] += 1
                logger.error(f"Error during detection: {e}")
                write_fail_line(full, f"Detection error: {e}")
    if stats["scans"] % SUMMARY_ROLLUP_EVERY_N_SCANS == 0:
        write_summary()

# ---------------------------
# WINDOWS SERVICE IMPL
# ---------------------------
class DMSConvertService(win32serviceutil.ServiceFramework):
    _svc_name_ = "DMSConvertService"
    _svc_display_name_ = "DMS Convert Service (Office -> PDF, A4)"
    _svc_description_ = ("Monitors a folder for extensionless Office files, detects type by signature, "
                         "converts to PDF (A4 for PPT/XLS/CSV), logs status, and maintains a summary.")

    def __init__(self, args):
        win32serviceutil.ServiceFramework.__init__(self, args)
        self.hWaitStop = win32event.CreateEvent(None, 0, 0, None)
        self.running = True

    def SvcDoRun(self):
        servicemanager.LogInfoMsg("DMSConvertService: Service starting")
        try:
            with open(PID_FILE, "w") as f:
                f.write(str(os.getpid()))
        except Exception: pass
        try:
            while self.running:
                try:
                    scan_once()
                    time.sleep(SCAN_INTERVAL_SECONDS)
                except Exception:
                    logger.exception("Unexpected error in main loop")
                    time.sleep(SCAN_INTERVAL_SECONDS)
        except Exception:
            logger.exception("Fatal error, service loop terminating")
        finally:
            servicemanager.LogInfoMsg("DMSConvertService: Service stopping")

    def SvcStop(self):
        self.ReportServiceStatus(win32service.SERVICE_STOP_PENDING)
        self.running = False
        win32event.SetEvent(self.hWaitStop)
        # send_alert(
        #     subject="[DMS Convert] Service stopped",
        #     body="The DMS Convert service has been stopped on this host."
        # )
        self.ReportServiceStatus(win32service.SERVICE_STOPPED)

if __name__ == "__main__":
    if len(sys.argv) == 1:
        print("Running in console mode. Press Ctrl+C to exit.")
        try:
            while True:
                scan_once()
                time.sleep(SCAN_INTERVAL_SECONDS)
        except KeyboardInterrupt:
            print("Exiting.")
            write_summary()
    else:
        win32serviceutil.HandleCommandLine(DMSConvertService)
