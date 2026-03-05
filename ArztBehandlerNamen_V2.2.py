#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Arzt-BehandlerAuslesenRechnungsprüfung_20260303_V2.1.py

Lokales Windows-orientiertes Python-Skript zur:
- Identifikation medizinischer Rechnungsbelege
- Extraktion und Validierung von Behandlernamen
- Integration geprüfter Behandlernamen in eine Config-Datei
- Startprüfung und Installationscheck

Aufrufmodell:
Scriptname [Aufrufparameter] [Prüfdaten] zu prüfende Dateien

Unterstützte Schalter:
  /Help | /Hilfe | /? | /H
  /Debug
  /Test
  /S
  /InstallCheck
  /InstallCheck=Prepare
  /ExtractProviders
  /Integrate=<Selektor>
  /Excel=<Angabe>

Selektoren:
  *.*        alle Dateien im aktuellen Ordner
  *.pdf      nur PDFs
  *.zip      ZIP-Dateien, Inhalt wird analysiert
  *.xls      Excel-Dateien
  *.xlsx     Excel-Dateien
"""

from __future__ import annotations

import configparser
import csv
import importlib.util
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional, Sequence

# Optional imports with specific exception handling
try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

try:
    import pytesseract
except ImportError:
    pytesseract = None

try:
    from PIL import Image
except ImportError:
    Image = None

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    Workbook = None
    load_workbook = None

try:
    import xlrd  # xlrd==1.2.0 for xls support
except ImportError:
    xlrd = None


# Exit codes
EXIT_OK = 0
EXIT_PARTIAL = 10
EXIT_ERROR = 20
EXIT_FATAL = 30

# Configuration constants
DEFAULT_OCR_MIN_LENGTH = 80
DEFAULT_CLASS_A_MIN = 24
DEFAULT_CLASS_B_MIN = 12
MAX_PROVIDER_NAME_LENGTH = 120
MIN_PROVIDER_NAME_LENGTH = 4
MAX_SNIPPET_LENGTH = 250
TEST_TIMEOUT = 10

HELP_TEXT = """
Zweck
-----
Lokales Skript zur Identifikation medizinischer Rechnungsbelege, zur Extraktion
von Behandlernamen und zur Integration geprüfter Behandlernamen in die Config.

Syntax
------
Scriptname [Aufrufparameter] [Prüfdaten] zu prüfende Dateien

Allgemeine Schalter
-------------------
/Help | /Hilfe | /? | /H
    Zeigt diese Hilfe an.

/Debug
    Aktiviert Debugmodus. Operative Dateiaktionen werden soweit möglich simuliert
    oder zusätzlich protokolliert.

/Test
    Wie Debug. Der Ablauf wird vollständig durchlaufen, produktive Dateiaktionen
    werden jedoch nicht ausgeführt.

/S
    Rekursive Verarbeitung inklusive Unterordner.

/InstallCheck
    Prüft Rahmenbedingungen, Ordner, Config, Importierbarkeit und optionale Tools.
    Führt sonst keine Verarbeitung aus.

/InstallCheck=Prepare
    Führt den Installationscheck aus und legt zusätzlich die benötigte
    Standard-Ordnerstruktur und eine Default-Config an, falls diese fehlt.

/ExtractProviders
    Aktiviert den Modus zur Extraktion möglicher Behandlernamen aus den
    übergebenen Dateien.

/Integrate=<Selektor>
    Erwartet eine oder mehrere Dateien mit geprüften Behandlernamen.
    Format: pro Zeile genau ein Name. Leere Zeilen sind erlaubt.
    Beispiel:
      /Integrate=Behandlerliste.txt
      /Integrate=*.txt
      /Integrate=Unterordner\*.txt

/Excel=<Angabe>
    Steuert die Auswertung von Excel-Dateien.
    Formen:
      /Excel=1,7,10
        -> erstes Sheet, nur Spalten 1, 7 und 10
      /Excel=Testsheet
        -> komplettes Sheet 'Testsheet'
      /Excel=Testsheet,1,2,9
        -> Sheet 'Testsheet', nur Spalten 1, 2 und 9

Dateiselektoren
---------------
*.*      -> alle Dateien im aktuellen Ordner
*.pdf    -> PDF-Dateien
*.zip    -> ZIP-Dateien, Inhalt wird entpackt und geprüft
*.xls    -> Excel-Dateien
*.xlsx   -> Excel-Dateien
Dateiname -> konkrete Datei
Pfad      -> konkreter Pfad

Beispiele
---------
python Script.py /InstallCheck
python Script.py /InstallCheck=Prepare
python Script.py *.pdf
python Script.py /S *.*
python Script.py /ExtractProviders /S *.pdf
python Script.py /Excel=Testsheet,1,2,9 *.xlsx
python Script.py /Integrate=Behandlerliste.txt
""".strip()


def now_ts() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")


def log_ts() -> str:
    return datetime.now().strftime("%Y%m%d-%H:%M:%S:%f")[:-3]


def normalize_text(text: str) -> str:
    """Normalize text by removing null bytes, normalizing whitespace and line endings."""
    if not text:
        return ""
    # Replace null bytes and normalize whitespace
    text = text.replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\r\n?", "\n", text)
    return text.strip()


# German character replacements as module constant
_GERMAN_CHAR_MAP = str.maketrans({
    "ä": "ae", "ö": "oe", "ü": "ue",
    "Ä": "Ae", "Ö": "Oe", "Ü": "Ue", "ß": "ss"
})

def simplify(text: str) -> str:
    """Simplify text by normalizing and replacing German characters."""
    if not text:
        return ""
    text = normalize_text(text)
    text = text.translate(_GERMAN_CHAR_MAP)
    return text.lower()


@dataclass
class ParsedArgs:
    raw_args: list[str]
    recurse: bool = False
    debug: bool = False
    test_mode: bool = False
    help_requested: bool = False
    extract_providers: bool = False
    installcheck: bool = False
    install_prepare: bool = False
    integrate_selector: Optional[str] = None
    excel_spec: Optional[str] = None
    selectors: list[str] = field(default_factory=list)


@dataclass
class RunContext:
    script_path: Path
    script_stem: str
    cwd: Path
    run_root: Path
    log_dir: Path
    debug_dir: Path
    feedback_dir: Path
    results_dir: Path
    temp_dir: Path
    error_dir: Path
    process_log: Path
    result_log: Path
    config_path: Path
    args: ParsedArgs


def parse_cli(argv: Sequence[str]) -> ParsedArgs:
    parsed = ParsedArgs(raw_args=list(argv))
    for arg in argv:
        a = arg.strip()
        al = a.lower()

        if al in ("/help", "/hilfe", "/?", "/h", "--help", "-h"):
            parsed.help_requested = True
        elif al == "/s":
            parsed.recurse = True
        elif al == "/debug":
            parsed.debug = True
        elif al == "/test":
            parsed.test_mode = True
        elif al == "/extractproviders":
            parsed.extract_providers = True
        elif al == "/installcheck":
            parsed.installcheck = True
        elif al == "/installcheck=prepare":
            parsed.installcheck = True
            parsed.install_prepare = True
        elif al.startswith("/integrate="):
            parsed.integrate_selector = a.split("=", 1)[1].strip()
        elif al.startswith("/excel="):
            parsed.excel_spec = a.split("=", 1)[1].strip()
        else:
            parsed.selectors.append(a)
    if parsed.test_mode:
        parsed.debug = True
    if not parsed.selectors and not parsed.help_requested and not parsed.installcheck and not parsed.integrate_selector:
        parsed.selectors = ["*.*"]
    return parsed


def parse_excel_spec(spec: Optional[str]) -> tuple[Optional[str], Optional[list[int]]]:
    if not spec:
        return None, None
    parts = [p.strip() for p in spec.split(",") if p.strip()]
    if not parts:
        return None, None

    def is_int(s: str) -> bool:
        return bool(re.fullmatch(r"\d+", s))

    if all(is_int(p) for p in parts):
        return None, [int(p) for p in parts]
    if len(parts) == 1:
        return parts[0], None
    sheet = parts[0]
    cols = [int(p) for p in parts[1:] if is_int(p)]
    return sheet, cols or None


def ensure_dir(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)


def build_run_context(args: ParsedArgs) -> RunContext:
    script_path = Path(sys.argv[0]).resolve()
    script_stem = script_path.stem
    cwd = Path.cwd()
    run_root = cwd / f"{now_ts()}_{script_stem}"
    log_dir = run_root / "Logs"
    debug_dir = run_root / "Debug"
    feedback_dir = run_root / "Feedback"
    results_dir = run_root / "Ergebnisse"
    temp_dir = run_root / "Temp"
    error_dir = run_root / "Error"

    for p in (run_root, log_dir, debug_dir, feedback_dir, results_dir, temp_dir, error_dir):
        ensure_dir(p)

    process_log = log_dir / "process.log"
    result_log = log_dir / "result.log"
    config_path = script_path.with_suffix(".config")
    return RunContext(
        script_path=script_path,
        script_stem=script_stem,
        cwd=cwd,
        run_root=run_root,
        log_dir=log_dir,
        debug_dir=debug_dir,
        feedback_dir=feedback_dir,
        results_dir=results_dir,
        temp_dir=temp_dir,
        error_dir=error_dir,
        process_log=process_log,
        result_log=result_log,
        config_path=config_path,
        args=args,
    )


def log_line(path: Path, status: str, message: str, **fields) -> None:
    extra = " ".join(f"{k}={json.dumps(v, ensure_ascii=False)}" for k, v in fields.items())
    line = f"{log_ts()} | {status:<5} | {message}"
    if extra:
        line += f" | {extra}"
    with path.open("a", encoding="utf-8") as f:
        f.write(line + "\n")


def write_default_config(path: Path) -> None:
    """Write a default configuration file with all necessary sections."""
    cfg = configparser.ConfigParser()
    cfg["general"] = {
        "enable_ocr": "true",
        "ocr_min_text_length": str(DEFAULT_OCR_MIN_LENGTH),
        "copy_class_a": "true",
        "copy_class_b": "true",
        "debug_simulate_file_actions": "true",
        "tesseract_cmd": "",
    }
    cfg["thresholds"] = {
        "class_a_min": str(DEFAULT_CLASS_A_MIN),
        "class_b_min": str(DEFAULT_CLASS_B_MIN),
    }
    cfg["weights"] = {
        "filename_dr_prefix": "60",
        "provider_name_match": "20",
        "strong_medical_keyword": "12",
        "medical_keyword": "6",
        "negative_keyword": "-10",
        "ocr_bonus": "1",
        "medical_invoice_context_bonus": "8",
        "provider_label_bonus": "10",
        "provider_from_filename_bonus": "8",
    }
    cfg["providers"] = {
        "validated_names": "",
    }
    cfg["keywords_positive_strong"] = {
        "terms": "goä||goae||goz||icd||diagnose||behandlungsdatum||rezept||verordnung||privatärztliche verrechnungsstelle||privataerztliche verrechnungsstelle||pvs||patient||behandler||leistungserbringer||arzt||ärztin||aerztin||facharzt||praxis||mvz||medizinisches versorgungszentrum||klinikum||klinik||krankenhaus||uniklinik||labor||laborgemeinschaft||radiologie||pathologie||nuklearmedizin||zahnarzt||kieferorthopaedie||kfo"
    }
    cfg["keywords_positive"] = {
        "terms": "therapie||befund||versicherter||versicherungsnehmer||apotheke||sanitätshaus||sanitaetshaus||hilfsmittel||physiotherapie||ergotherapie||logopaedie||psychotherapie||orthopaedie||chirurgie||neurochirurgie||schmerztherapie||kardiologie||dermatologie||hno||urologie||gynaekologie||gynäkologie||heilmittel||arzneimittel||medikament||blutentnahme||mrt||ct||röntgen||roentgen||ultraschall||sonographie||privatliquidation||liquidation||rechnungsnummer||arztbericht||arztpraxis||gemeinschaftspraxis||dentallabor||hoergeraete||hörgeräte||optiker"
    }
    cfg["keywords_negative"] = {
        "terms": "amazon||paypal||aldi||lidl||rewe||edeka||hornbach||obi||telekom||vodafone||1&1||stadtwerke||werkstatt||restaurant||hotel||bahn||flug||energie||ikea||otto||zalando||media markt||saturn||notebooksbilliger||db vertrieb||sixt||eurowings"
    }
    cfg["keywords_invoice_context"] = {
        "terms": "rechnung||rechnungsnummer||liquidation||betrag||summe||gesamtbetrag||honorar||fällig||faellig||ust||mwst||zahlbar||iban||bankverbindung"
    }
    cfg["provider_labels"] = {
        "terms": "behandler||behandelnder arzt||behandelnde ärztin||behandelnde aerztin||arzt||ärztin||aerztin||rechnungsteller||leistungserbringer||praxis||institut||klinik||klinikum||labor||mvz"
    }
    with path.open("w", encoding="utf-8") as f:
        cfg.write(f)

def load_config(path: Path) -> configparser.ConfigParser:
    """Load configuration file, creating default if it doesn't exist."""
    if not path.exists():
        write_default_config(path)
    
    cfg = configparser.ConfigParser()
    try:
        cfg.read(path, encoding="utf-8")
    except Exception as e:
        # If config is corrupted, create a new default one
        print(f"Warnung: Konfigurationsdatei konnte nicht geladen werden: {e}")
        print("Erstelle neue Standardkonfiguration...")
        write_default_config(path)
        cfg.read(path, encoding="utf-8")
    
    return cfg


def split_terms(raw: str) -> list[str]:
    """Split terms by || delimiter and filter empty strings."""
    if not raw:
        return []
    return [t.strip() for t in raw.split("||") if t.strip()]


def get_provider_names(cfg: configparser.ConfigParser) -> list[str]:
    """Get validated provider names from configuration."""
    raw = cfg.get("providers", "validated_names", fallback="")
    if not raw:
        return []
    names = [n.strip() for n in raw.split("||") if n.strip()]
    return names


def set_provider_names(cfg: configparser.ConfigParser, names: list[str], path: Path) -> None:
    """Set validated provider names in configuration."""
    if not names:
        unique = []
    else:
        # Remove duplicates while preserving case-insensitive sorting
        unique = sorted(dict.fromkeys(n.strip() for n in names if n.strip()), key=str.lower)
    
    if "providers" not in cfg:
        cfg["providers"] = {}
    cfg["providers"]["validated_names"] = "||".join(unique)
    
    try:
        with path.open("w", encoding="utf-8") as f:
            cfg.write(f)
    except Exception as e:
        raise RuntimeError(f"Fehler beim Schreiben der Konfiguration: {e}") from e


def importable(module_name: str) -> bool:
    return importlib.util.find_spec(module_name) is not None


def check_tesseract(cfg: configparser.ConfigParser) -> tuple[bool, str]:
    """Check if Tesseract OCR is available and working."""
    if pytesseract is None:
        return False, "pytesseract nicht importierbar"
    
    cmd = cfg.get("general", "tesseract_cmd", fallback="").strip()
    if cmd:
        pytesseract.pytesseract.tesseract_cmd = cmd
    
    try:
        tesseract_exe = pytesseract.pytesseract.tesseract_cmd or "tesseract"
        result = subprocess.run(
            [tesseract_exe, "--version"],
            capture_output=True,
            text=True,
            timeout=TEST_TIMEOUT,
            check=False
        )
        
        ok = result.returncode == 0
        output = result.stdout or result.stderr
        msg = output.splitlines()[0] if output else "keine Ausgabe"
        return ok, msg
        
    except subprocess.TimeoutExpired:
        return False, "Tesseract-Test: Timeout"
    except FileNotFoundError:
        return False, "Tesseract-Executable nicht gefunden"
    except Exception as e:
        return False, f"Tesseract-Test Fehler: {e}"


def start_check(ctx: RunContext, cfg: configparser.ConfigParser) -> tuple[bool, list[str]]:
    findings: list[str] = []
    ok = True

    if not ctx.script_path.exists():
        findings.append("Skriptpfad ist nicht ermittelbar.")
        ok = False

    try:
        ensure_dir(ctx.run_root)
    except Exception as e:
        findings.append(f"Laufzeitordner nicht anlegbar: {e}")
        ok = False

    for d in (ctx.log_dir, ctx.results_dir, ctx.temp_dir):
        try:
            ensure_dir(d)
        except Exception as e:
            findings.append(f"Ordner nicht anlegbar: {d} ({e})")
            ok = False

    if not ctx.config_path.exists():
        findings.append("Config nicht vorhanden. Es wird eine Default-Config benötigt.")
        ok = False

    if fitz is None:
        findings.append("PyMuPDF (fitz) ist nicht importierbar.")
        ok = False

    if not importable("csv"):
        findings.append("Standardmodul csv nicht importierbar.")
        ok = False

    if cfg.getboolean("general", "enable_ocr", fallback=True):
        t_ok, t_msg = check_tesseract(cfg)
        findings.append(f"OCR-Prüfung: {'OK' if t_ok else 'WARN/ERR'} - {t_msg}")
        if not t_ok:
            ok = False

    if ctx.args.integrate_selector and ctx.args.extract_providers:
        findings.append("Konflikt: /Integrate und /ExtractProviders gleichzeitig ist unzulässig.")
        ok = False

    return ok, findings


def install_check(ctx: RunContext, cfg: configparser.ConfigParser) -> int:
    log_line(ctx.process_log, "START", "Installationscheck gestartet", prepare=ctx.args.install_prepare)
    ok, findings = start_check(ctx, cfg)
    if ctx.args.install_prepare:
        ensure_dir(ctx.run_root)
        ensure_dir(ctx.log_dir)
        ensure_dir(ctx.results_dir)
        ensure_dir(ctx.temp_dir)
        ensure_dir(ctx.error_dir)
        if not ctx.config_path.exists():
            write_default_config(ctx.config_path)
            findings.append(f"Default-Config angelegt: {ctx.config_path}")
    report = ctx.results_dir / "installcheck_report.txt"
    report.write_text("\n".join(findings), encoding="utf-8")
    for item in findings:
        log_line(ctx.process_log, "OK" if ok else "WARN", item)
    code = EXIT_OK if ok else EXIT_ERROR
    log_line(ctx.process_log, "OK" if ok else "ERR", "Installationscheck beendet", exit_code=code)
    return code


def match_selectors(base_dir: Path, selectors: list[str], recurse: bool) -> list[Path]:
    paths: list[Path] = []
    if not selectors:
        selectors = ["*.*"]
    for selector in selectors:
        sel_path = Path(selector)
        if sel_path.exists():
            if sel_path.is_dir():
                it = sel_path.rglob("*") if recurse else sel_path.glob("*")
                paths.extend([p for p in it if p.is_file()])
            elif sel_path.is_file():
                paths.append(sel_path.resolve())
            continue

        if recurse:
            found = list(base_dir.rglob(selector))
        else:
            found = list(base_dir.glob(selector))
        paths.extend([p.resolve() for p in found if p.is_file()])

    unique = sorted(dict.fromkeys(paths))
    return unique


def is_excel_file(path: Path) -> bool:
    return path.suffix.lower() in (".xls", ".xlsx")


def read_excel_text(path: Path, excel_spec: Optional[str]) -> str:
    sheet_name, columns = parse_excel_spec(excel_spec)
    texts: list[str] = []

    if path.suffix.lower() == ".xlsx":
        if load_workbook is None:
            raise RuntimeError("openpyxl nicht verfügbar.")
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
        for row in ws.iter_rows(values_only=True):
            values = []
            for idx, value in enumerate(row, start=1):
                if columns and idx not in columns:
                    continue
                if value is None:
                    continue
                values.append(str(value))
            if values:
                texts.append(" | ".join(values))
    else:
        if xlrd is None:
            raise RuntimeError("xlrd nicht verfügbar.")
        book = xlrd.open_workbook(path)
        sheet = book.sheet_by_name(sheet_name) if sheet_name and sheet_name in book.sheet_names() else book.sheet_by_index(0)
        for r in range(sheet.nrows):
            values = []
            for c in range(sheet.ncols):
                idx = c + 1
                if columns and idx not in columns:
                    continue
                value = sheet.cell_value(r, c)
                if value in ("", None):
                    continue
                values.append(str(value))
            if values:
                texts.append(" | ".join(values))
    return "\n".join(texts)


def pdf_text_direct(path: Path) -> str:
    """Extract text directly from PDF using PyMuPDF."""
    if fitz is None:
        raise RuntimeError("PyMuPDF nicht verfügbar.")
    
    text_parts: list[str] = []
    try:
        with fitz.open(str(path)) as doc:
            for page in doc:
                text_parts.append(page.get_text("text"))
    except Exception as e:
        raise RuntimeError(f"Fehler beim Öffnen der PDF-Datei: {e}") from e
    
    return normalize_text("\n".join(text_parts))


def pdf_text_ocr(path: Path, ctx: RunContext, cfg: configparser.ConfigParser) -> str:
    """Extract text from PDF using OCR (Tesseract)."""
    if fitz is None or pytesseract is None or Image is None:
        return ""
    
    cmd = cfg.get("general", "tesseract_cmd", fallback="").strip()
    if cmd:
        pytesseract.pytesseract.tesseract_cmd = cmd
    
    texts: list[str] = []
    try:
        with fitz.open(str(path)) as doc:
            for i, page in enumerate(doc):
                try:
                    # Use higher DPI for better OCR results
                    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                    img_path = ctx.temp_dir / f"{path.stem}_p{i+1}.png"
                    pix.save(str(img_path))
                    
                    try:
                        with Image.open(img_path) as img:
                            text = pytesseract.image_to_string(img, lang="deu+eng")
                    except Exception:
                        # Fallback: direct path instead of PIL object
                        text = pytesseract.image_to_string(str(img_path), lang="deu+eng")
                    
                    texts.append(text)
                    
                    # Clean up temp file immediately
                    try:
                        img_path.unlink()
                    except Exception:
                        pass
                        
                except Exception as e:
                    log_line(ctx.process_log, "WARN", "OCR fehler für Seite", page=i+1, file=str(path), error=str(e))
                    texts.append("")
    except Exception as e:
        log_line(ctx.process_log, "ERR", "OCR komplett fehlgeschlagen", file=str(path), error=str(e))
        return ""
    
    return normalize_text("\n".join(texts))


def extract_text_from_path(path: Path, ctx: RunContext, cfg: configparser.ConfigParser) -> tuple[str, str]:
    """Extract text from various file formats."""
    suffix = path.suffix.lower()
    
    if suffix == ".pdf":
        direct = ""
        try:
            direct = pdf_text_direct(path)
        except (RuntimeError, ImportError) as e:
            log_line(ctx.process_log, "WARN", "PDF-Bibliothek nicht verfügbar", file=str(path), error=str(e))
        except Exception as e:
            log_line(ctx.process_log, "WARN", "Direkte PDF-Extraktion fehlgeschlagen", file=str(path), error=str(e))
        min_len = cfg.getint("general", "ocr_min_text_length", fallback=DEFAULT_OCR_MIN_LENGTH)
        if len(direct.strip()) >= min_len:
            return direct, "pdf-text"
        if cfg.getboolean("general", "enable_ocr", fallback=True):
            ocr = pdf_text_ocr(path, ctx, cfg)
            combined = (direct + "\n" + ocr).strip()
            return combined, "pdf-ocr" if ocr else "pdf-text"
        return direct, "pdf-text"
    if suffix in (".txt", ".csv", ".log", ".md", ".ini", ".config"):
        return path.read_text(encoding="utf-8", errors="ignore"), "text"
    if suffix in (".xls", ".xlsx"):
        return read_excel_text(path, ctx.args.excel_spec), "excel"
    if suffix == ".zip":
        texts = []
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            with zipfile.ZipFile(path) as zf:
                zf.extractall(tmp)
            for child in sorted(tmp.rglob("*")):
                if child.is_file():
                    try:
                        txt, mode = extract_text_from_path(child, ctx, cfg)
                        if txt.strip():
                            texts.append(f"[DATEI:{child.name}|{mode}]\n{txt}")
                    except Exception as e:
                        log_line(ctx.process_log, "WARN", "Fehler bei ZIP-Inhalt", zip=str(path), file=str(child), error=str(e))
        return "\n".join(texts), "zip"
    return "", "unsupported"


def score_document(path: Path, text: str, cfg: configparser.ConfigParser) -> tuple[int, str, list[str], list[str]]:
    positive_hits: list[str] = []
    negative_hits: list[str] = []
    score = 0
    filename = path.name
    filename_lower = simplify(filename)
    body = simplify(text)

    if filename_lower.startswith("dr."):
        score += cfg.getint("weights", "filename_dr_prefix", fallback=60)
        positive_hits.append("Dateiname beginnt mit 'Dr.'")

    strong_terms = split_terms(cfg.get("keywords_positive_strong", "terms", fallback=""))
    positive_terms = split_terms(cfg.get("keywords_positive", "terms", fallback=""))
    negative_terms = split_terms(cfg.get("keywords_negative", "terms", fallback=""))
    invoice_terms = split_terms(cfg.get("keywords_invoice_context", "terms", fallback=""))
    provider_labels = split_terms(cfg.get("provider_labels", "terms", fallback=""))

    strong_hit_count = 0
    medical_hit_count = 0
    invoice_hit_count = 0
    provider_label_hits = 0

    for term in strong_terms:
        if term in body or term in filename_lower:
            score += cfg.getint("weights", "strong_medical_keyword", fallback=12)
            positive_hits.append(term)
            strong_hit_count += 1

    for term in positive_terms:
        if term in body or term in filename_lower:
            score += cfg.getint("weights", "medical_keyword", fallback=6)
            positive_hits.append(term)
            medical_hit_count += 1

    for term in negative_terms:
        if term in body or term in filename_lower:
            score += cfg.getint("weights", "negative_keyword", fallback=-10)
            negative_hits.append(term)

    for term in invoice_terms:
        if term in body:
            invoice_hit_count += 1

    for term in provider_labels:
        if term in body:
            provider_label_hits += 1

    if (strong_hit_count + medical_hit_count) > 0 and invoice_hit_count > 0:
        score += cfg.getint("weights", "medical_invoice_context_bonus", fallback=8)
        positive_hits.append("Kontextbonus: Medizin + Rechnung")

    if provider_label_hits > 0:
        score += cfg.getint("weights", "provider_label_bonus", fallback=10)
        positive_hits.append("Kontextbonus: Behandler-/Leistungserbringer-Label")

    provider_names = get_provider_names(cfg)
    provider_matches = 0
    for name in provider_names:
        simple_name = simplify(name)
        if simple_name and (simple_name in body or simple_name in filename_lower):
            provider_matches += 1
            positive_hits.append(f"Behandlername:{name}")
    if provider_matches:
        score += provider_matches * cfg.getint("weights", "provider_name_match", fallback=20)

    if any(tok in filename_lower for tok in ("praxis", "klinik", "labor", "sanitätshaus", "sanitaetshaus", "apotheke", "mvz", "zahnarzt")):
        score += cfg.getint("weights", "provider_from_filename_bonus", fallback=8)
        positive_hits.append("Dateiname enthaelt medizinischen Absenderhinweis")

    a_min = cfg.getint("thresholds", "class_a_min", fallback=DEFAULT_CLASS_A_MIN)
    b_min = cfg.getint("thresholds", "class_b_min", fallback=DEFAULT_CLASS_B_MIN)
    if score >= a_min:
        cls = "A"
    elif score >= b_min:
        cls = "B"
    elif score > 0:
        cls = "C"
    else:
        cls = "C"
    return score, cls, positive_hits, negative_hits

_PROVIDER_PATTERNS = [
    re.compile(r"\b(?:dr\.|prof\.|pd)\s+[A-ZÄÖÜ][A-Za-zÄÖÜäöüß.\-]+(?:\s+[A-ZÄÖÜ][A-Za-zÄÖÜäöüß.\-]+){0,3}", re.IGNORECASE),
    re.compile(r"(?im)^(?:behandler|behandelnder arzt|behandelnde ärztin|behandelnde aerztin|arzt|ärztin|aerztin|rechnungsteller|leistungserbringer)\s*[:\-]\s*([^\n]{3,120})$"),
    re.compile(r"(?im)^(?:praxis|gemeinschaftspraxis|mvz|medizinisches versorgungszentrum|klinikum|klinik|krankenhaus|labor|laborgemeinschaft|radiologie|pathologie|zahnarztpraxis|sanitätshaus|sanitaetshaus)\s*[:\-]?\s*([^\n]{3,120})$"),
]

_PROVIDER_STOPWORDS = {
    "rechnung", "rechnungsnummer", "beleg", "patient", "versicherter", "versicherungsnehmer",
    "diagnose", "behandlung", "therapie", "bank", "iban", "bic", "summe", "betrag", "ust",
    "gesamtbetrag", "zahlbar", "fällig", "faellig", "rezept", "verordnung", "geburtsdatum",
}

_PROVIDER_REJECT_PATTERNS = [
    re.compile(r"\bde\d{20}\b", re.IGNORECASE),
    re.compile(r"\b(?:rechnungsnummer|kundennummer|versichertennummer|geburtsdatum|betrag|summe|iban|bic)\b", re.IGNORECASE),
    re.compile(r"^\s*[\d\W_]+\s*$", re.IGNORECASE),
]

def normalize_provider_name(name: str) -> str:
    name = normalize_text(name)
    name = re.sub(r"\s{2,}", " ", name)
    name = re.sub(r"^[\-\:\;\|]+", "", name)
    name = re.sub(r"[\-\:\;\|]+$", "", name)
    return name.strip()

def validate_provider_name(name: str) -> tuple[bool, str]:
    """Validate if a string is a valid provider name."""
    if not name:
        return False, "leer"
    
    name_stripped = name.strip()
    if len(name_stripped) < MIN_PROVIDER_NAME_LENGTH:
        return False, "zu kurz"
    if len(name_stripped) > MAX_PROVIDER_NAME_LENGTH:
        return False, "zu lang"
    
    simple = simplify(name_stripped)

    tokens = set(re.findall(r"[a-zA-ZäöüÄÖÜß]+", simple))
    if any(sw in tokens for sw in _PROVIDER_STOPWORDS):
        return False, "enthaelt stopwort"

    for pat in _PROVIDER_REJECT_PATTERNS:
        if pat.search(name_stripped):
            return False, "enthaelt verbotenen inhalt"

    letters = re.findall(r"[A-Za-zÄÖÜäöüß]", name_stripped)
    if len(letters) < MIN_PROVIDER_NAME_LENGTH:
        return False, "zu wenig buchstaben"

    title_or_org = bool(re.search(
        r"(?:\bdr\.?|\bprof\.?|\bpd\b|\bpraxis\b|\bmvz\b|\bklinik\b|"
        r"\bklinikum\b|\bkrankenhaus\b|\blabor\b|\bapotheke\b|"
        r"\bsanitätshaus\b|\bsanitaetshaus\b|\binstitut\b)", 
        name_stripped, re.IGNORECASE
    ))
    cap_words = len(re.findall(r"\b[A-ZÄÖÜ][A-Za-zÄÖÜäöüß.\-]+\b", name_stripped))
    
    if not title_or_org and cap_words < 2:
        return False, "zu wenig namensstruktur"
    
    return True, "ok"

def is_valid_provider_name(name: str) -> bool:
    ok, _ = validate_provider_name(name)
    return ok

def extract_provider_candidates(text: str) -> tuple[list[str], list[str], list[str]]:
    candidates: list[str] = []
    rejected: list[str] = []
    buffer_lines: list[str] = []
    lines = [normalize_text(line) for line in text.splitlines() if line.strip()]
    for line in lines:
        normalized_line = normalize_provider_name(line)
        if len(normalized_line) < 4:
            continue

        label_match = re.match(r"(?i)^(behandler|behandelnder arzt|behandelnde ärztin|behandelnde aerztin|arzt|ärztin|aerztin|rechnungsteller|leistungserbringer)\s*[:\-]\s*(.+)$", normalized_line)
        if label_match:
            candidate = normalize_provider_name(label_match.group(2))
            ok, reason = validate_provider_name(candidate)
            if ok:
                candidates.append(candidate)
                buffer_lines.append(f"LABEL|{candidate}")
            else:
                rejected.append(f"{candidate} | {reason}")
            continue

        for pattern in _PROVIDER_PATTERNS:
            for match in pattern.finditer(normalized_line):
                candidate = match.group(1) if match.lastindex else match.group(0)
                candidate = normalize_provider_name(candidate)
                ok, reason = validate_provider_name(candidate)
                if ok:
                    candidates.append(candidate)
                    buffer_lines.append(f"PATTERN|{candidate}")
                else:
                    rejected.append(f"{candidate} | {reason}")

    unique_candidates = sorted(dict.fromkeys(candidates), key=str.lower)
    unique_rejected = sorted(dict.fromkeys(rejected), key=str.lower)
    unique_buffer = sorted(dict.fromkeys(buffer_lines), key=str.lower)
    return unique_candidates, unique_rejected, unique_buffer

def copy_if_needed(src: Path, dest_dir: Path, ctx: RunContext) -> None:
    """Copy file to destination if not in test mode."""
    ensure_dir(dest_dir)
    target = dest_dir / src.name
    
    if ctx.args.debug or ctx.args.test_mode:
        log_line(ctx.process_log, "OK", "Dateiaktion simuliert", source=str(src), target=str(target))
        return
    
    try:
        shutil.copy2(src, target)
        log_line(ctx.process_log, "OK", "Datei kopiert", source=str(src), target=str(target))
    except Exception as e:
        log_line(ctx.process_log, "ERR", "Fehler beim Kopieren", source=str(src), target=str(target), error=str(e))
        raise RuntimeError(f"Datei konnte nicht kopiert werden: {e}") from e


def write_csv_and_txt(rows: list[dict], csv_path: Path, txt_path: Path) -> None:
    """Write results to both CSV and TXT format."""
    if not rows:
        rows = []
    
    # Define fieldnames with fallback
    fieldnames = (
        list(rows[0].keys()) if rows 
        else ["file", "score", "class", "source_mode", "positive_hits", "negative_hits", "snippet"]
    )
    
    # Write CSV with UTF-8 BOM for Excel compatibility
    try:
        with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames, delimiter=";")
            writer.writeheader()
            for row in rows:
                writer.writerow(row)
    except Exception as e:
        raise RuntimeError(f"Fehler beim Schreiben der CSV-Datei: {e}") from e
    
    # Write readable TXT format
    try:
        with txt_path.open("w", encoding="utf-8") as f:
            f.write(" ; ".join(fieldnames) + "\n")
            f.write("-" * 120 + "\n")
            for row in rows:
                f.write(" ; ".join(str(row.get(fn, "")) for fn in fieldnames) + "\n")
    except Exception as e:
        raise RuntimeError(f"Fehler beim Schreiben der TXT-Datei: {e}") from e


def write_xlsx(rows: list[dict], xlsx_path: Path) -> None:
    """Write results to Excel format."""
    if Workbook is None:
        return
    
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Ergebnisse"
        
        if rows:
            headers = list(rows[0].keys())
            ws.append(headers)
            for row in rows:
                ws.append([row.get(h, "") for h in headers])
        else:
            ws.append(["Hinweis"])
            ws.append(["Keine Daten"])
        
        wb.save(xlsx_path)
    except Exception as e:
        # Log error but don't fail the whole process
        print(f"Warnung: Excel-Datei konnte nicht erstellt werden: {e}")


def integrate_provider_files(selector: str, ctx: RunContext, cfg: configparser.ConfigParser) -> int:
    files = match_selectors(ctx.cwd, [selector], ctx.args.recurse)
    valid: list[str] = []
    invalid: list[str] = []
    for path in files:
        try:
            for line in path.read_text(encoding="utf-8", errors="ignore").splitlines():
                name = normalize_provider_name(line)
                if not name:
                    continue
                if is_valid_provider_name(name):
                    valid.append(name)
                else:
                    invalid.append(name)
        except Exception as e:
            invalid.append(f"{path.name}: {e}")
            log_line(ctx.process_log, "WARN", "Integrationsdatei nicht lesbar", file=str(path), error=str(e))
    current = get_provider_names(cfg)
    merged = current + valid
    set_provider_names(cfg, merged, ctx.config_path)
    (ctx.results_dir / "integrate_validated.txt").write_text("\n".join(sorted(dict.fromkeys(valid))), encoding="utf-8")
    (ctx.results_dir / "integrate_rejected.txt").write_text("\n".join(sorted(dict.fromkeys(invalid))), encoding="utf-8")
    log_line(ctx.process_log, "OK", "Integration abgeschlossen", accepted=len(valid), rejected=len(invalid), config=str(ctx.config_path))
    return EXIT_OK if valid or not invalid else EXIT_PARTIAL


def classify_files(files: list[Path], ctx: RunContext, cfg: configparser.ConfigParser) -> int:
    rows: list[dict] = []
    partial = False
    class_a_dir = ctx.results_dir / "01_A_medizinisch"
    class_b_dir = ctx.results_dir / "02_B_pruefen"
    class_c_dir = ctx.results_dir / "03_C_nicht_medizinisch"
    class_d_dir = ctx.results_dir / "04_D_fehler"

    for file in files:
        try:
            text, source_mode = extract_text_from_path(file, ctx, cfg)
            score, cls, pos, neg = score_document(file, text, cfg)
            if not text.strip() and file.suffix.lower() not in (".zip",):
                cls = "D"
            row = {
                "file": str(file),
                "score": score,
                "class": cls,
                "source_mode": source_mode,
                "positive_hits": " | ".join(pos),
                "negative_hits": " | ".join(neg),
                "snippet": normalize_text(text[:MAX_SNIPPET_LENGTH].replace("\n", " ")) if text else "",
            }
            rows.append(row)
            log_line(ctx.result_log, "OK", "Datei klassifiziert", file=str(file), score=score, cls=cls, mode=source_mode)
            if cls == "A" and cfg.getboolean("general", "copy_class_a", fallback=True):
                copy_if_needed(file, class_a_dir, ctx)
            elif cls == "B" and cfg.getboolean("general", "copy_class_b", fallback=True):
                copy_if_needed(file, class_b_dir, ctx)
            elif cls == "C":
                copy_if_needed(file, class_c_dir, ctx)
            else:
                copy_if_needed(file, class_d_dir, ctx)
        except Exception as e:
            partial = True
            log_line(ctx.process_log, "ERR", "Fehler bei Klassifikation", file=str(file), error=str(e), trace=traceback.format_exc())
            rows.append({
                "file": str(file),
                "score": "",
                "class": "D",
                "source_mode": "error",
                "positive_hits": "",
                "negative_hits": "",
                "snippet": str(e),
            })
            try:
                copy_if_needed(file, class_d_dir, ctx)
            except Exception:
                pass

    csv_path = ctx.results_dir / "klassifikation.csv"
    txt_path = ctx.results_dir / "klassifikation.txt"
    xlsx_path = ctx.results_dir / "klassifikation.xlsx"
    write_csv_and_txt(rows, csv_path, txt_path)
    write_xlsx(rows, xlsx_path)

    counts = Counter(r["class"] for r in rows)
    stats = [
        f"Gesamt: {len(rows)}",
        f"A: {counts.get('A', 0)}",
        f"B: {counts.get('B', 0)}",
        f"C: {counts.get('C', 0)}",
        f"D: {counts.get('D', 0)}",
    ]
    (ctx.results_dir / "statistik.txt").write_text("\n".join(stats), encoding="utf-8")
    return EXIT_PARTIAL if partial else EXIT_OK


def extract_providers(files: list[Path], ctx: RunContext, cfg: configparser.ConfigParser) -> int:
    validated: list[str] = []
    rejected: list[str] = []
    buffer_lines: list[str] = []
    rows: list[dict] = []
    partial = False
    for file in files:
        try:
            text, source_mode = extract_text_from_path(file, ctx, cfg)
            candidates, rejected_local, buffer_local = extract_provider_candidates(text)
            validated.extend(candidates)
            rejected.extend(rejected_local)
            buffer_lines.extend(buffer_local)
            rows.append({
                "file": str(file),
                "source_mode": source_mode,
                "validated_count": len(candidates),
                "rejected_count": len(rejected_local),
                "validated": " | ".join(candidates),
                "rejected": " | ".join(rejected_local),
            })
            log_line(ctx.result_log, "OK", "Behandler extrahiert", file=str(file), validated=len(candidates), rejected=len(rejected_local), mode=source_mode)
        except Exception as e:
            partial = True
            rejected.append(f"{file.name}: {e}")
            log_line(ctx.process_log, "ERR", "Fehler bei Behandlerextraktion", file=str(file), error=str(e))
    validated_unique = sorted(dict.fromkeys(validated), key=str.lower)
    rejected_unique = sorted(dict.fromkeys(rejected), key=str.lower)
    buffer_unique = sorted(dict.fromkeys(buffer_lines), key=str.lower)
    (ctx.results_dir / "behandler_validated.txt").write_text("\n".join(validated_unique), encoding="utf-8")
    (ctx.results_dir / "behandler_rejected.txt").write_text("\n".join(rejected_unique), encoding="utf-8")
    (ctx.results_dir / "behandler_kandidaten_puffer.txt").write_text("\n".join(buffer_unique), encoding="utf-8")
    write_csv_and_txt(rows, ctx.results_dir / "behandler_extraktion.csv", ctx.results_dir / "behandler_extraktion.txt")
    return EXIT_PARTIAL if partial else EXIT_OK

def main(argv: Sequence[str]) -> int:
    """Main entry point for the application."""
    try:
        args = parse_cli(argv)
        if args.help_requested:
            print(HELP_TEXT)
            return EXIT_OK

        ctx = build_run_context(args)
        
        # Ensure config exists or can be created
        if not ctx.config_path.exists() and args.install_prepare:
            write_default_config(ctx.config_path)
        
        try:
            cfg = load_config(ctx.config_path)
        except Exception as e:
            print(f"Fehler beim Laden der Konfiguration: {e}")
            return EXIT_FATAL

        log_line(ctx.process_log, "START", "Skriptstart", 
                args=list(argv), cwd=str(ctx.cwd), run_root=str(ctx.run_root))
        
        ok, findings = start_check(ctx, cfg)
        for item in findings:
            log_line(ctx.process_log, "OK" if ok else "WARN", item)

        if args.installcheck:
            return install_check(ctx, cfg)

        if not ok:
            log_line(ctx.process_log, "FATAL", "Startprüfung fehlgeschlagen")
            print("Startprüfung fehlgeschlagen. Details siehe Installationsreport/Logs.")
            return EXIT_FATAL

        if args.integrate_selector:
            return integrate_provider_files(args.integrate_selector, ctx, cfg)

        files = match_selectors(ctx.cwd, args.selectors, args.recurse)
        if not files:
            log_line(ctx.process_log, "ERR", "Keine Dateien gefunden", selectors=args.selectors)
            print("Keine Dateien gefunden.")
            return EXIT_ERROR

        if args.extract_providers:
            return extract_providers(files, ctx, cfg)
        
        return classify_files(files, ctx, cfg)
        
    except KeyboardInterrupt:
        print("\nAbbruch durch Benutzer.")
        return EXIT_ERROR
    except Exception as e:
        print(f"Unerwarteter Fehler: {e}")
        return EXIT_FATAL


if __name__ == "__main__":
    try:
        sys.exit(main(sys.argv[1:]))
    except Exception as e:
        print(f"Kritischer Fehler: {e}")
        sys.exit(EXIT_FATAL)
