#!/usr/bin/env python3
"""
fill_pdf.py — Batch PDF form filler from spreadsheet data.

Usage:
    python fill_pdf.py --input data.xlsx --template template.pdf --output ./generated/
    python fill_pdf.py --input data.csv  --template template.pdf --output ./generated/ --mapping mapping.json
    python fill_pdf.py --template template.pdf --list-fields
    python fill_pdf.py --input data.xlsx --template template.pdf --output ./generated/ --flatten

Author: Senior Automation Engineer
"""

import argparse
import json
import logging
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import pandas as pd
from pypdf import PdfReader, PdfWriter
from pypdf.generic import (
    BooleanObject,
    NameObject,
    NumberObject,
    ArrayObject,
)

# ──────────────────────────────────────────────────────────────────────────────
# Logging setup
# ──────────────────────────────────────────────────────────────────────────────

def setup_logging(output_dir: Path, verbose: bool = False) -> logging.Logger:
    """Configure dual-sink logging: console + rotating log file."""
    log_path = output_dir / "fill_pdf.log"
    log_level = logging.DEBUG if verbose else logging.INFO

    logger = logging.getLogger("fill_pdf")
    logger.setLevel(logging.DEBUG)  # capture everything; handlers filter

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
    )

    # Console handler
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(log_level)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    # File handler — always DEBUG so the log file is complete
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    return logger


# ──────────────────────────────────────────────────────────────────────────────
# Spreadsheet loader
# ──────────────────────────────────────────────────────────────────────────────

class SpreadsheetLoader:
    """Load CSV or Excel files into a list of row dicts."""

    SUPPORTED_EXTENSIONS = {".csv", ".xlsx", ".xls", ".xlsm", ".ods"}

    def __init__(self, path: str):
        self.path = Path(path)
        if not self.path.exists():
            raise FileNotFoundError(f"Input file not found: {self.path}")
        ext = self.path.suffix.lower()
        if ext not in self.SUPPORTED_EXTENSIONS:
            raise ValueError(
                f"Unsupported file type '{ext}'. Supported: {self.SUPPORTED_EXTENSIONS}"
            )

    def load(self) -> list[dict]:
        """Return list of row dicts with string keys and string-coerced values."""
        ext = self.path.suffix.lower()
        if ext == ".csv":
            df = pd.read_csv(self.path, dtype=str, keep_default_na=False)
        else:
            df = pd.read_excel(self.path, dtype=str, keep_default_na=False)

        # Strip whitespace from column names and string values
        df.columns = df.columns.str.strip()
        def clean_cell(x):
            # Remove pandas Timestamp time part
            if isinstance(x, pd.Timestamp):
                return x.strftime("%m/%d/%Y")

            # Handle datetime objects
            if hasattr(x, "date") and not isinstance(x, str):
                try:
                    return x.strftime("%m/%d/%Y")
                except:
                    pass

            # Strings stay unchanged
            if isinstance(x, str):
                return x.strip()

            return x

        df = df.map(clean_cell)

        rows = df.to_dict(orient="records")
        return rows


# ──────────────────────────────────────────────────────────────────────────────
# Field mapper
# ──────────────────────────────────────────────────────────────────────────────

class FieldMapper:
    """
    Resolves spreadsheet column names → PDF field names.

    Priority order:
      1. Explicit mapping from JSON config  (spreadsheet_col → pdf_field)
      2. Identity mapping                   (column name == pdf field name)
      3. Case-insensitive / normalised match (strip spaces, underscores)
    """

    def __init__(self, mapping_path: Optional[str] = None, pdf_fields: list[str] = None):
        self.explicit: dict[str, str] = {}   # spreadsheet col  → pdf field
        self.reverse:  dict[str, str] = {}   # pdf field (lower) → pdf field
        self.static_values: dict[str, str] = {}  # NEW (kept simple, no redesign)

        if mapping_path:
            self._load_json(mapping_path)

        # Build reverse lookup for fuzzy matching
        for field in (pdf_fields or []):
            self.reverse[self._normalise(field)] = field

    # ------------------------------------------------------------------
    def _load_json(self, path: str) -> None:
        p = Path(path)
        if not p.exists():
            raise FileNotFoundError(f"Mapping file not found: {p}")

        with open(p, encoding="utf-8") as f:
            data = json.load(f)

        # 👇 KEEP ORIGINAL BEHAVIOR
        if isinstance(data, dict) and "mappings" in data:
            mappings = data["mappings"]
        else:
            mappings = data

        if not isinstance(mappings, dict):
            raise ValueError("Mapping JSON must be a dict of {spreadsheet_col: pdf_field}")

        self.explicit = {
            str(k).strip(): str(v).strip()
            for k, v in mappings.items()
        }

        # 👇 ADD STATIC SUPPORT (non-breaking)
        if isinstance(data, dict) and "static_values" in data:
            static = data["static_values"]
            if isinstance(static, dict):
                self.static_values = {
                    str(k).strip(): str(v).strip()
                    for k, v in static.items()
                }
    
    def _clean_date(self, value: str) -> str:
        try:
            # Handles "2026-04-14 00:00:00"
            dt = pd.to_datetime(value, errors="coerce")
            if pd.notna(dt):
                return dt.strftime("%m/%d/%Y")
        except:
            pass
        return value

    # ------------------------------------------------------------------
    @staticmethod
    def _normalise(s: str) -> str:
        """Lowercase + collapse non-alphanumeric runs to a single underscore."""
        return re.sub(r"[^a-z0-9]+", "_", s.lower()).strip("_")

    # ------------------------------------------------------------------
    def _resolve_special_value(self, value: str) -> str:
        """Handle dynamic tokens (minimal, non-invasive)."""
        if value == "__TODAY__":
            return datetime.now().strftime("%m/%d/%Y")
        return value

    # ------------------------------------------------------------------
    def resolve(self, col_name: str) -> Optional[str]:
        """Return the PDF field name for a spreadsheet column, or None."""
        # 1. Explicit
        if col_name in self.explicit:
            return self.explicit[col_name]

        # 2. Identity
        if col_name in self.reverse.values():
            return col_name

        # 3. Normalised fuzzy match
        norm = self._normalise(col_name)
        return self.reverse.get(norm)

    # ------------------------------------------------------------------
    def build_field_data(self, row: dict) -> dict[str, str]:
        """Map a spreadsheet row to a {pdf_field: value} dict."""
        result = {}

        # 👇 ORIGINAL LOGIC (slightly enhanced for tokens)
        for col, val in row.items():
            pdf_field = self.resolve(col)
            if pdf_field and val not in ("", None):
                cleaned = self._clean_date(val)
                result[pdf_field] = self._resolve_special_value(str(cleaned))

        # 👇 ADD STATIC VALUES (non-breaking fallback)
        for field, value in self.static_values.items():
            if field not in result:
                result[field] = self._resolve_special_value(value)

        return result


# ──────────────────────────────────────────────────────────────────────────────
# PDF inspector
# ──────────────────────────────────────────────────────────────────────────────

class PDFInspector:
    """Introspect a fillable PDF template."""

    def __init__(self, template_path: str):
        self.path = Path(template_path)
        if not self.path.exists():
            raise FileNotFoundError(f"PDF template not found: {self.path}")
        self._reader: Optional[PdfReader] = None

    @property
    def reader(self) -> PdfReader:
        if self._reader is None:
            self._reader = PdfReader(str(self.path))
        return self._reader

    def get_fields(self) -> dict[str, Any]:
        """Return raw AcroForm fields dict (field_name → current value)."""
        fields = self.reader.get_fields()
        return fields or {}

    def list_field_names(self) -> list[str]:
        return sorted(self.get_fields().keys())

    def has_acroform(self) -> bool:
        return bool(self.get_fields())

    def print_field_summary(self) -> None:
        """Pretty-print field names and their types to stdout."""
        fields = self.get_fields()
        if not fields:
            print("⚠️  No AcroForm fields detected in this PDF.")
            print("   The PDF may be a scanned/flat document or use non-standard forms.")
            return

        print(f"\n{'─'*60}")
        print(f"  PDF: {self.path.name}")
        print(f"  Fields found: {len(fields)}")
        print(f"{'─'*60}")

        for name, field_obj in sorted(fields.items()):
            ft = field_obj.get("/FT", "Unknown")
            # /FT values: /Tx = text, /Btn = button/checkbox, /Ch = choice, /Sig = signature
            type_map = {"/Tx": "Text", "/Btn": "Checkbox/Radio", "/Ch": "Choice/Dropdown", "/Sig": "Signature"}
            readable_type = type_map.get(str(ft), str(ft))
            current_val = field_obj.get("/V", "")
            print(f"  • {name:<40} [{readable_type}]  default={current_val!r}")

        print(f"{'─'*60}\n")


# ──────────────────────────────────────────────────────────────────────────────
# PDF form filler
# ──────────────────────────────────────────────────────────────────────────────

class PDFFiller:
    """
    Fill a single PDF template with a dict of field values.

    Uses pypdf's low-level writer to update AcroForm field values
    and optionally flatten (lock) the resulting PDF.
    """

    def __init__(self, template_path: str, flatten: bool = False):
        self.template_path = Path(template_path)
        self.flatten = flatten

    # ------------------------------------------------------------------
    def fill(self, field_data: dict[str, str], output_path: Path) -> None:
        reader = PdfReader(str(self.template_path))
        writer = PdfWriter()
        writer.append(reader)

        # Apply to ALL pages
        for page in writer.pages:
            writer.update_page_form_field_values(
                page,
                field_data,
                auto_regenerate=True,
            )

        # Force AcroForm refresh
        if "/AcroForm" in writer._root_object:
            writer._root_object["/AcroForm"].update({
                NameObject("/NeedAppearances"): BooleanObject(True)
            })

        if self.flatten:
            self._flatten_writer(writer)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "wb") as f:
            writer.write(f)

    # ------------------------------------------------------------------
    @staticmethod
    def _flatten_writer(writer: PdfWriter) -> None:
        """
        Mark all form fields as read-only by removing the AcroForm entry.
        This is the most portable 'flatten' approach — removes interactive fields
        so the PDF renders as a plain document in all viewers.

        For a proper visual flatten (bake field text into page content),
        you'd need a renderer like Ghostscript or WeasyPrint.
        """
        if "/AcroForm" in writer._root_object:
            acroform = writer._root_object["/AcroForm"]
            # Set NeedAppearances to False (good hygiene)
            acroform.update({NameObject("/NeedAppearances"): BooleanObject(False)})
            # Mark all fields read-only (Ff bit 0)
            if "/Fields" in acroform:
                for field_ref in acroform["/Fields"]:
                    field = field_ref.get_object()
                    current_ff = int(field.get("/Ff", NumberObject(0)))
                    field.update({NameObject("/Ff"): NumberObject(current_ff | 1)})


# ──────────────────────────────────────────────────────────────────────────────
# Batch processor
# ──────────────────────────────────────────────────────────────────────────────

class BatchProcessor:
    """Orchestrate loading, mapping, filling, and reporting for all rows."""

    def __init__(
        self,
        input_path: str,
        template_path: str,
        output_dir: str,
        mapping_path: Optional[str] = None,
        name_column: Optional[str] = None,
        flatten: bool = False,
        verbose: bool = False,
    ):
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)

        self.logger = setup_logging(self.output_dir, verbose)
        self.template_path = template_path
        self.name_column = name_column
        self.flatten = flatten

        # Validate template
        self.inspector = PDFInspector(template_path)
        if not self.inspector.has_acroform():
            self.logger.warning(
                "Template has no detectable AcroForm fields. "
                "Output PDFs may be blank. Use --list-fields to inspect."
            )

        # Load spreadsheet
        self.logger.info(f"Loading spreadsheet: {input_path}")
        loader = SpreadsheetLoader(input_path)
        self.rows = loader.load()
        self.logger.info(f"  → {len(self.rows)} rows loaded")

        # Build mapper
        pdf_fields = self.inspector.list_field_names()
        self.logger.debug(f"PDF fields available: {pdf_fields}")
        self.mapper = FieldMapper(mapping_path, pdf_fields)

        # Filler
        self.filler = PDFFiller(template_path, flatten=flatten)

        # Stats
        self._success = 0
        self._failures: list[tuple[int, str]] = []  # (row_index, error_msg)

    # ------------------------------------------------------------------
    def _make_output_filename(self, row: dict, index: int) -> str:
        """Derive a safe filename from the name column or row index."""
        if self.name_column and self.name_column in row and row[self.name_column]:
            raw = str(row[self.name_column])
        else:
            raw = f"row_{index + 1:04d}"
        # Sanitise: keep alphanumerics, hyphens, underscores, spaces→underscores
        safe = re.sub(r"[^\w\-]", "_", raw).strip("_")
        safe = re.sub(r"_+", "_", safe)  # collapse multiple underscores
        return f"{safe}.pdf"

    # ------------------------------------------------------------------
    def run(self) -> None:
        """Process all rows and write a summary report."""
        self.logger.info(f"Starting batch: {len(self.rows)} PDFs → {self.output_dir}")
        start = datetime.now()

        for idx, row in enumerate(self.rows):
            filename = self._make_output_filename(row, idx)
            output_path = self.output_dir / filename
            self.logger.info(f"[{idx+1}/{len(self.rows)}] Filling → {filename}")

            try:
                field_data = self.mapper.build_field_data(row)

                if not field_data:
                    self.logger.warning(
                        f"  Row {idx+1}: No mappable fields found. "
                        "Check column names or provide a --mapping file."
                    )

                self.logger.debug(f"  Field data: {field_data}")
                self.filler.fill(field_data, output_path)
                self._success += 1
                self.logger.info(f"  ✓ Saved: {output_path}")

            except Exception as exc:
                msg = f"{type(exc).__name__}: {exc}"
                self._failures.append((idx + 1, msg))
                self.logger.error(f"  ✗ Row {idx+1} failed — {msg}")

        elapsed = (datetime.now() - start).total_seconds()
        self._print_summary(elapsed)

    # ------------------------------------------------------------------
    def _print_summary(self, elapsed: float) -> None:
        total = len(self.rows)
        self.logger.info("")
        self.logger.info("─" * 50)
        self.logger.info(f"BATCH COMPLETE in {elapsed:.1f}s")
        self.logger.info(f"  Total rows : {total}")
        self.logger.info(f"  ✓ Success  : {self._success}")
        self.logger.info(f"  ✗ Failed   : {len(self._failures)}")
        if self._failures:
            self.logger.info("  Failed rows:")
            for row_num, err in self._failures:
                self.logger.info(f"    Row {row_num}: {err}")
        self.logger.info(f"  Log saved  : {self.output_dir / 'fill_pdf.log'}")
        self.logger.info("─" * 50)


# ──────────────────────────────────────────────────────────────────────────────
# CLI
# ──────────────────────────────────────────────────────────────────────────────

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="fill_pdf",
        description="Batch-fill PDF forms from a spreadsheet.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Fill PDFs, naming outputs by the 'Name' column
  python fill_pdf.py --input employees.xlsx --template form.pdf --output ./out/ --name-col Name

  # Use a JSON field-mapping file
  python fill_pdf.py --input data.csv --template form.pdf --output ./out/ --mapping mapping.json

  # Flatten output PDFs (make non-editable)
  python fill_pdf.py --input data.xlsx --template form.pdf --output ./out/ --flatten

  # Inspect PDF field names before running
  python fill_pdf.py --template form.pdf --list-fields
        """,
    )

    parser.add_argument(
        "--input", "-i",
        metavar="FILE",
        help="Spreadsheet file (.csv, .xlsx, .xls)",
    )
    parser.add_argument(
        "--template", "-t",
        metavar="PDF",
        required=True,
        help="Fillable PDF template",
    )
    parser.add_argument(
        "--output", "-o",
        metavar="DIR",
        default="./generated",
        help="Output directory for filled PDFs (default: ./generated)",
    )
    parser.add_argument(
        "--mapping", "-m",
        metavar="JSON",
        help="Optional JSON file mapping spreadsheet columns → PDF field names",
    )
    parser.add_argument(
        "--name-col", "-n",
        metavar="COLUMN",
        help="Spreadsheet column to use for output filename (default: row index)",
    )
    parser.add_argument(
        "--flatten",
        action="store_true",
        help="Make output PDFs non-editable (flatten form fields)",
    )
    parser.add_argument(
        "--list-fields",
        action="store_true",
        help="Print all field names in the PDF template and exit",
    )
    parser.add_argument(
        "--verbose", "-v",
        action="store_true",
        help="Enable debug-level logging to console",
    )

    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    # ── List-fields mode ────────────────────────────────────────────────
    if args.list_fields:
        inspector = PDFInspector(args.template)
        inspector.print_field_summary()
        sys.exit(0)

    # ── Batch mode ──────────────────────────────────────────────────────
    if not args.input:
        parser.error("--input is required unless using --list-fields")

    processor = BatchProcessor(
        input_path=args.input,
        template_path=args.template,
        output_dir=args.output,
        mapping_path=args.mapping,
        name_column=args.name_col,
        flatten=args.flatten,
        verbose=args.verbose,
    )
    processor.run()


if __name__ == "__main__":
    main()