# /// script
# requires-python = ">=3.12"
# dependencies = [
#     "numpy>=1.26",
#     "reportlab>=4.0",
#     "pikepdf>=9.0",
#     "pillow>=10.0",
#     "tifffile>=2024.1.0",
#     "imagecodecs>=2024.1.0",
#     "resvg-py>=0.1",
# ]
# ///
"""Photo Calendar — Windows 11 High-DPI GUI, PDF/X-4:2010 Generator, Rasterizer & GDI Printer.

Generates strictly color-managed, single-page PDF/X-4:2010 (ISO 15930-7) calendar
sheets (months 01..12 plus cover sheet month 13) on Windows 11 from tagged 3-channel
RGB JPEG and 8/16-bit TIFF photographs, rasterizes them with Ghostscript, and prints
them via Windows Win32 GDI:
  - Lossless JPEG (/DCTDecode, 8-bit) and lossless 8/16-bit RGB TIFF (/FlateDecode,
    big-endian 16-bit) embedding without pixel resampling or color conversion.
  - Per-object ICC rendering intents: source photograph with embedded ICC profile
    and user-selected /RelativeColorimetric or /Perceptual intent; semi-transparent
    bottom bar (/ca 0.5) and exact-mm Calibri typography in /ICCBased sRGB with
    /RelativeColorimetric intent.
  - Page /Group transparency blending space, 3-channel RGB printer /OutputIntents
    (/S /GTS_PDFX), synchronized Document Info + uncompressed UTF-8 XMP metadata,
    and a 6-point pikepdf PDF/X-4 self-audit on every generated PDF.
  - Ghostscript PDF diagnosis (-dPDFINFO) and 24-bit (8-bit/channel) LZW TIFF
    rasterization (-sDEVICE=tiff24nc -dUsePDFX3Profile=0) at the printer's native
    DPI, followed by centered 1:1 device-pixel banded Win32 GDI printing.
"""

from __future__ import annotations

import base64
import calendar
from collections.abc import Callable
import ctypes
from ctypes import wintypes
from dataclasses import dataclass, field, replace
import datetime
from decimal import Decimal
import hashlib
import io
import json
import logging
import os
from pathlib import Path
import queue
import re
import struct
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import tkinter.font as tkfont
import traceback
from types import TracebackType
import uuid
from xml.sax.saxutils import escape as xml_escape
import zlib

import numpy as np
import pikepdf
from PIL import Image, ImageOps, ImageTk
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
import resvg_py
import tifffile

# ==============================================================================
# Configuration Constants
# ==============================================================================

APP_TITLE = "Photo Calendar"
APP_USER_MODEL_ID = "PhotoCalendar.DesktopApp"


def _default_config_file_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "PhotoCalendar" / "config.json"
    return Path.home() / "AppData" / "Roaming" / "PhotoCalendar" / "config.json"


CONFIG_FILE_PATH = _default_config_file_path()

# Placeholder texts shown when no value has been chosen yet
PLACEHOLDER_PRINTER = "Please select printer"
PLACEHOLDER_PROFILE = "Please select printer colour profile"
PLACEHOLDER_GHOSTSCRIPT = "Please select path name for ghostscript"

# Rasterization & printing configuration constants
IMAGE_RENDERING_INTENT_OPTIONS: tuple[str, ...] = ("Relative", "Perceptual")
DEFAULT_IMAGE_RENDERING_INTENT = "Relative"
DEFAULT_BLACK_POINT_COMPENSATION = True
GHOSTSCRIPT_PATH = Path(r"C:\Program Files\gs\gs10.08.1\bin\gswin64c.exe")
CALENDAR_LOG_FILENAME = "calendar.log"

# Country / Region & Layout options exposed in the GUI
DEFAULT_CALENDAR_LOCATION = "Bavaria, Germany"
COUNTRY_OPTIONS: tuple[str, ...] = ("Bavaria, Germany",)

# Bleed margin (in mm) added on each of the four edges (0.5 mm per edge -> +1.0 mm page width & height)
EDGE_BLEED_MM = 0.5
PAGE_BLEED_ADDITION_MM = 2.0 * EDGE_BLEED_MM


@dataclass(frozen=True)
class CalendarLayoutSpec:
    """Nominal calendar layout dimensions and bottom-bar typography parameters (in mm)."""

    name: str
    nominal_width_mm: float
    nominal_height_mm: float
    nominal_rectangle_height_mm: float
    text_target_height_mm: float
    month_to_days_gap_mm: float
    inter_day_gap_mm: float

    @property
    def page_width_mm(self) -> float:
        return self.nominal_width_mm + PAGE_BLEED_ADDITION_MM

    @property
    def page_height_mm(self) -> float:
        return self.nominal_height_mm + PAGE_BLEED_ADDITION_MM

    @property
    def rectangle_height_mm(self) -> float:
        """Actual rendered bottom overlay bar height in mm (nominal height + 0.5 mm bottom bleed)."""
        return self.nominal_rectangle_height_mm + EDGE_BLEED_MM

    @property
    def text_bottom_bleed_offset_mm(self) -> float:
        """Vertical upward shift in mm compensating for the 0.5 mm bottom trim bleed."""
        return EDGE_BLEED_MM


DEFAULT_LAYOUT_NAME = "Landscape 420 mm x 280 mm"
CALENDAR_LAYOUTS: dict[str, CalendarLayoutSpec] = {
    "Landscape 420 mm x 280 mm": CalendarLayoutSpec(
        name="Landscape 420 mm x 280 mm",
        nominal_width_mm=420.0,
        nominal_height_mm=280.0,
        nominal_rectangle_height_mm=19.0,
        text_target_height_mm=4.0,
        month_to_days_gap_mm=12.0,
        inter_day_gap_mm=5.0,
    ),
    "Landscape 600 mm x 400 mm": CalendarLayoutSpec(
        name="Landscape 600 mm x 400 mm",
        nominal_width_mm=600.0,
        nominal_height_mm=400.0,
        nominal_rectangle_height_mm=27.0,
        text_target_height_mm=5.8,
        month_to_days_gap_mm=17.4,
        inter_day_gap_mm=7.3,
    ),
}
LAYOUT_OPTIONS: tuple[str, ...] = tuple(CALENDAR_LAYOUTS.keys())


def resolve_calendar_layout(layout_name: str) -> CalendarLayoutSpec:
    """Resolve a GUI layout option name into its CalendarLayoutSpec."""
    spec = CALENDAR_LAYOUTS.get(layout_name.strip())
    if spec is None:
        raise ValueError(
            f"Unsupported Layout {layout_name!r} (expected one of {LAYOUT_OPTIONS})."
        )
    return spec


MONTH_NAMES: dict[str, list[str]] = {
    "Bavaria, Germany": [
        "Januar", "Februar", "März", "April", "Mai", "Juni",
        "Juli", "August", "September", "Oktober", "November", "Dezember",
    ],
}

# English labels for the 13 GUI thumbnail slots (1..12 = January..December, 13 = Cover)
SLOT_ENGLISH_LABELS: dict[int, str] = {
    1: "January",
    2: "February",
    3: "March",
    4: "April",
    5: "May",
    6: "June",
    7: "July",
    8: "August",
    9: "September",
    10: "October",
    11: "November",
    12: "December",
    13: "Cover",
}

# System Font & ICC Color Profile Paths
WINDOWS_COLOR_DIR = Path(r"C:\Windows\System32\spool\drivers\color")
FONT_PATH = Path(r"C:\Windows\Fonts\Calibri.ttf")
SRGB_PROFILE_PATH = WINDOWS_COLOR_DIR / "sRGB Color Space Profile.icm"

# Batch requirement toggle
REQUIRE_ALL_13_SLOTS = False  # [ADJUST IF NEEDED] False requires >= 1 loaded slot; True requires all 13 slots

# TrimBox inset relative to MediaBox (in mm; actual MediaBox comes from selected Layout + 1.0 mm)
TRIM_INSET_MM = 0.0  # [ADJUST IF NEEDED] 0.0 copies MediaBox to TrimBox; set 0.5 for nominal TrimBox

# Bottom Overlay Bar & Exact-Millimeter Typography (per-layout dimensions live in CALENDAR_LAYOUTS)
HORIZONTAL_MARGIN_MM = 10.0     # Minimum left and right safe margin inside the bottom overlay bar
TEXT_HEIGHT_MODE = "cap_height" # "cap_height" (physical capital/digit height) or "em_size" (nominal font size)

# Colors defined as 8-bit sRGB tuples (0..255) -> divide by 255.0 for /ICCBased sRGB floats (do NOT gamma-linearize)
RECTANGLE_SRGB = (220, 220, 220)  # [ADJUST IF NEEDED] Light grey
RECTANGLE_OPACITY = 0.50          # 50% opacity (PDF ca = 0.5)
NORMAL_TEXT_SRGB = (0, 0, 0)      # Tagged sRGB black (must NOT use DeviceGray)
HOLIDAY_TEXT_SRGB = (195, 32, 20) # Sunday / Bavarian bank holiday red

# Slot extraction rule: month01..month13, month_01..month_13, month-01..month-13 (case-insensitive)
SLOT_FILENAME_PATTERN = re.compile(r"(?i)(?:^|[^a-z0-9])month[_-]?(0[1-9]|1[0-3])(?!\d)")

JPEG_EXTENSIONS: frozenset[str] = frozenset({".jpg", ".jpeg"})
TIFF_EXTENSIONS: frozenset[str] = frozenset({".tif", ".tiff"})
SUPPORTED_IMAGE_EXTENSIONS: frozenset[str] = JPEG_EXTENSIONS | TIFF_EXTENSIONS

# Help Dialog Markdown Content
HELP_MARKDOWN = """\
# Tips for High-Quality Printing

## Exporting Files from Adobe Photoshop Lightroom
- Soft-proof your images using your printer's ICC colour profile (**Relative** rendering intent with **Simulate Paper & Ink** / Black Point Compensation is recommended), and select the same profile, intent, and Black Point Compensation in Photo Calendar.
- Crop images to a **3:2 landscape** aspect ratio so no unexpected cropping occurs, keeping key details clear of the semi-transparent bottom calendar bar (`19 mm` on `420 × 280 mm`, `27 mm` on `600 × 400 mm`).
- For best quality, export as **ZIP-compressed, 16-bit-per-channel RGB TIFF** in the **ProPhoto RGB** colour space (without transparency/alpha). Tagged 8-bit RGB TIFF and JPEG files are also supported.
- Filenames must include `month-01` for January, `month-02` for February, …, `month-12` for December, and `month-13` for the cover sheet (`month01` and `month_01` are also accepted).

## Calendar Layout & Trim Bleed
- The generated and printed image dimensions are **1 mm larger** in both width and height than the nominal layout size (`421 × 281 mm` or `601 × 401 mm`), providing a `0.5 mm` bleed on all four edges for clean trimming without white borders.

## Printer Settings
- Ensure the configured paper's **printable area** (physical sheet size minus the printer's non-printable hardware margins, typically ~`3 mm` per side) is at least `421 × 281 mm` or `601 × 401 mm`. Disable any driver scaling (*Fit to Page* / borderless expansion).
- Select the exact **Media Type** and **Print Quality** for which your ICC colour profile was created.
- **Crucial:** Switch **off** colour management in **Printer Settings** (e.g. *Off — No Color Adjustment* in the Epson driver) to prevent double colour conversion.

## Ghostscript & Output Files
- Install 64-bit Ghostscript on Windows and select the console executable **`gswin64c.exe`** (typically under `C:\\Program Files\\gs\\gs<version>\\bin\\gswin64c.exe`) — do **not** select `gswin64.exe`.
- Generated PDF/X-4 files, rasterized TIFFs, and `calendar.log` are saved in a new `temp` (`temp (1)`, `temp (2)`, …) subfolder inside your source image folder.

## Housekeeping
- Delete the temporary output folder (`temp`, `temp (1)`, …) after you have verified and finished printing to free up disk space.
"""

# Embedded Application Icon SVG
APP_ICON_SVG = """\
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="64" height="64">
  <defs>
    <linearGradient id="sky" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#38BDF8" />
      <stop offset="100%" stop-color="#BAE6FD" />
    </linearGradient>
    <clipPath id="photo-clip">
      <rect x="11" y="30" width="42" height="23" rx="3.5" />
    </clipPath>
  </defs>

  <rect x="6" y="12" width="52" height="46" rx="8" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="2" />
  <path d="M5 20a9 9 0 0 1 9-9h36a9 9 0 0 1 9 9v5H5z" fill="#E5484D" />

  <rect x="17" y="5" width="6" height="13" rx="3" fill="#334155" />
  <rect x="18.5" y="7" width="1.5" height="6" rx="0.75" fill="#94A3B8" />
  <rect x="41" y="5" width="6" height="13" rx="3" fill="#334155" />
  <rect x="42.5" y="7" width="1.5" height="6" rx="0.75" fill="#94A3B8" />

  <g clip-path="url(#photo-clip)">
    <rect x="11" y="30" width="42" height="23" fill="url(#sky)" />
    <circle cx="44" cy="36.5" r="3.2" fill="#FDE047" />
    <path d="M27 53l13-13 13 13z" fill="#0D9488" />
    <path d="M11 53l13-15 14 15z" fill="#0F766E" />
  </g>
</svg>
"""

# ==============================================================================
# Internal Unit & PDF Constants
# ==============================================================================

PT_PER_MM = 72.0 / 25.4
MM_PER_PT = 25.4 / 72.0
FONT_INTERNAL_NAME = "CalendarCalibri"
CREATOR_APPLICATION = "Photo Calendar"
PRODUCER_APPLICATION = f"pikepdf {pikepdf.__version__}"

LOGGER = logging.getLogger("photo_calendar")
_CALENDAR_LOG_LOCK = threading.RLock()


class CalendarLogHandler(logging.Handler):
    """Thread-safe silent logging handler that buffers and writes records to calendar.log."""

    def __init__(self) -> None:
        super().__init__(level=logging.INFO)
        self._pending_entries: list[str] = []
        self._batch_resolver: Callable[[], list[Path]] | None = None
        self._recent_log_paths: list[Path] = []

    def _format_record_block(self, record: logging.LogRecord) -> str:
        dt = datetime.datetime.fromtimestamp(record.created).astimezone()
        timestamp = dt.strftime("%Y-%m-%d %H:%M:%S %z")
        msg = self.format(record).replace("\r\n", "\n").rstrip()
        logger_suffix = (
            f" ({record.name})"
            if record.name and record.name != "photo_calendar"
            else ""
        )
        return (
            f"{'=' * 80}\n"
            f"[{timestamp}] {record.levelname}{logger_suffix}\n"
            f"{'-' * 80}\n"
            f"{msg}\n\n"
        )

    def bind_batch_resolver(self, resolver: Callable[[], list[Path]]) -> None:
        with _CALENDAR_LOG_LOCK:
            self._batch_resolver = resolver

    def unbind_batch_resolver(self) -> None:
        with _CALENDAR_LOG_LOCK:
            self._batch_resolver = None

    def record_active_log_path(self, log_path: Path) -> None:
        with _CALENDAR_LOG_LOCK:
            if log_path not in self._recent_log_paths:
                self._recent_log_paths.append(log_path)

    def flush_pending_to_paths_unlocked(self, log_paths: list[Path]) -> None:
        if not self._pending_entries or not log_paths:
            return
        combined = "".join(self._pending_entries)
        written_any = False
        for log_path in log_paths:
            try:
                log_path.parent.mkdir(parents=True, exist_ok=True)
                with log_path.open("a", encoding="utf-8") as fp:
                    fp.write(combined)
                if log_path not in self._recent_log_paths:
                    self._recent_log_paths.append(log_path)
                written_any = True
            except OSError:
                pass
        if written_any:
            self._pending_entries.clear()

    def flush_pending_to_existing_recent_logs(self) -> None:
        """Flush buffered entries on app shutdown only to already-existing temp folders."""
        with _CALENDAR_LOG_LOCK:
            if not self._pending_entries or not self._recent_log_paths:
                return
            existing = [p for p in self._recent_log_paths if p.parent.is_dir()]
            if existing:
                self.flush_pending_to_paths_unlocked(existing)

    def emit(self, record: logging.LogRecord) -> None:
        try:
            block = self._format_record_block(record)
            with _CALENDAR_LOG_LOCK:
                if self._batch_resolver is not None:
                    target_paths = self._batch_resolver()
                    if target_paths:
                        self._pending_entries.append(block)
                        self.flush_pending_to_paths_unlocked(target_paths)
                        return
                self._pending_entries.append(block)
        except Exception:
            pass


CALENDAR_LOG_HANDLER = CalendarLogHandler()


def configure_silent_calendar_logging() -> None:
    """Disable all console logging/warnings and route all log records into CALENDAR_LOG_HANDLER."""
    root_logger = logging.getLogger()
    root_logger.handlers = [CALENDAR_LOG_HANDLER]
    root_logger.setLevel(logging.INFO)
    LOGGER.handlers.clear()
    LOGGER.propagate = True
    LOGGER.setLevel(logging.INFO)
    logging.lastResort = None
    logging.captureWarnings(True)


def _append_raw_calendar_log_block(log_path: Path, block: str) -> None:
    """Thread-safely flush any buffered LOGGER records and append a formatted entry to calendar.log."""
    with _CALENDAR_LOG_LOCK:
        if CALENDAR_LOG_HANDLER._pending_entries:
            if CALENDAR_LOG_HANDLER._batch_resolver is not None:
                targets = CALENDAR_LOG_HANDLER._batch_resolver()
                if log_path not in targets:
                    targets = [*targets, log_path]
            else:
                targets = [log_path]
            CALENDAR_LOG_HANDLER.flush_pending_to_paths_unlocked(targets)
        log_path.parent.mkdir(parents=True, exist_ok=True)
        with log_path.open("a", encoding="utf-8") as fp:
            fp.write(block)
        CALENDAR_LOG_HANDLER.record_active_log_path(log_path)


configure_silent_calendar_logging()


# ==============================================================================
# Data Structures
# ==============================================================================

@dataclass(frozen=True)
class ICCProfileInfo:
    """Parsed metadata and raw bytes for an ICC color profile."""

    raw_bytes: bytes
    color_space_sig: str
    num_components: int
    alternate_space: pikepdf.Name
    description: str


@dataclass(frozen=True)
class ValidatedInputImage:
    """Validated JPEG or 8/16-bit RGB TIFF image stream ready for lossless PDF XObject embedding."""

    path: Path
    source_format: str                # "JPEG" or "TIFF"
    encoded_stream_bytes: bytes       # Raw DCT bytes (JPEG) or zlib-compressed interleaved RGB bytes (TIFF)
    pdf_filter: pikepdf.Name          # pikepdf.Name.DCTDecode or pikepdf.Name.FlateDecode
    width_px: int
    height_px: int
    bits_per_component: int           # 8 (JPEG / 8-bit TIFF) or 16 (16-bit big-endian TIFF)
    icc_info: ICCProfileInfo
    audit_payload_sha256: bytes       # SHA-256 of raw DCT stream (JPEG) or decoded big-endian RGB bytes (TIFF)
    audit_decoded_byte_len: int | None = None


@dataclass(frozen=True)
class FontSizing:
    """Resolved ReportLab font size and physical cap height in PDF points."""

    font_name: str
    font_size_pt: float
    cap_height_pt: float


@dataclass(frozen=True)
class LayoutToken:
    """Single positioned text token without ASCII space padding."""

    text: str
    srgb: tuple[int, int, int]
    width_pt: float
    gap_after_pt: float


@dataclass(frozen=True)
class SheetLayout:
    """Measured horizontal token sequence for a calendar month (1..12) or cover sheet (13)."""

    year: int
    slot: int
    display_label: str
    tokens: tuple[LayoutToken, ...]
    total_width_pt: float

    @property
    def total_width_mm(self) -> float:
        return self.total_width_pt * MM_PER_PT


@dataclass(frozen=True)
class PrinterPageMetrics:
    """Device-pixel page dimensions, printable area, hardware margins, and DPI from a GDI Printer DC."""

    dpi: PrinterDpi
    physical_width_px: int
    physical_height_px: int
    printable_width_px: int
    printable_height_px: int
    offset_x_px: int
    offset_y_px: int

    @property
    def physical_width_mm(self) -> float:
        return self.physical_width_px * 25.4 / self.dpi.xdpi

    @property
    def physical_height_mm(self) -> float:
        return self.physical_height_px * 25.4 / self.dpi.ydpi

    @property
    def printable_width_mm(self) -> float:
        return self.printable_width_px * 25.4 / self.dpi.xdpi

    @property
    def printable_height_mm(self) -> float:
        return self.printable_height_px * 25.4 / self.dpi.ydpi


@dataclass(frozen=True)
class PageFitPlacement:
    """Resolved orientation and physically centered GDI destination coordinates (in device pixels)."""

    rotation_deg: int
    placed_width_px: int
    placed_height_px: int
    x_px: int
    y_px: int
    raw_x_px: int
    raw_y_px: int

    @property
    def orientation_label(self) -> str:
        return "0° (as-is)" if self.rotation_deg == 0 else "90° clockwise"


@dataclass(frozen=True)
class PrintJobResult:
    """Summary of one completed Windows GDI print job."""

    job_id: int
    placement: PageFitPlacement
    status: str = "SUCCESS"


@dataclass(frozen=True)
class GeneratedSheetResult:
    """Summary of one generated and self-audited PDF/X-4 calendar sheet (and raster/print results)."""

    slot_label: str
    output_pdf_path: Path
    source_format: str
    bits_per_component: int
    source_icc_description: str
    output_tiff_path: Path | None = None
    calendar_log_path: Path | None = None
    print_result: PrintJobResult | None = None


@dataclass(frozen=True)
class PrinterDpi:
    """Horizontal and vertical raster resolution (DPI) queried from a Windows printer driver."""

    xdpi: int
    ydpi: int

    def __post_init__(self) -> None:
        if self.xdpi <= 0 or self.ydpi <= 0:
            raise ValueError(
                f"Printer DPI values must be positive; got {self.xdpi} x {self.ydpi}."
            )

    @property
    def ghostscript_r_flag(self) -> str:
        if self.xdpi == self.ydpi:
            return f"-r{self.xdpi}"
        return f"-r{self.xdpi}x{self.ydpi}"

    @property
    def display_label(self) -> str:
        if self.xdpi == self.ydpi:
            return f"{self.xdpi} dpi"
        return f"{self.xdpi}x{self.ydpi} dpi"


@dataclass(frozen=True)
class PrinterDriverSettings:
    """Persisted Windows DEVMODEW configuration and human-readable summary for a printer."""

    devmode_base64: str
    xdpi: int | None = None
    ydpi: int | None = None
    orientation: str | None = None
    paper_size_code: int | None = None
    paper_width_mm: float | None = None
    paper_length_mm: float | None = None
    form_name: str | None = None

    def decode_devmode_bytes(self) -> bytes | None:
        if not self.devmode_base64:
            return None
        try:
            raw = base64.b64decode(self.devmode_base64.encode("ascii"), validate=True)
            return raw if len(raw) >= 72 else None
        except Exception:
            return None

    def format_summary(self) -> str:
        parts: list[str] = []
        if self.xdpi is not None and self.ydpi is not None and self.xdpi > 0 and self.ydpi > 0:
            if self.xdpi == self.ydpi:
                parts.append(f"{self.xdpi} dpi")
            else:
                parts.append(f"{self.xdpi}×{self.ydpi} dpi")
        if self.orientation:
            parts.append(self.orientation.capitalize())
        if (
            self.paper_width_mm is not None
            and self.paper_length_mm is not None
            and self.paper_width_mm > 0
            and self.paper_length_mm > 0
        ):
            parts.append(f"{self.paper_width_mm:.1f} × {self.paper_length_mm:.1f} mm")
        elif self.form_name:
            parts.append(self.form_name)
        return " · ".join(parts)

    def to_json_dict(self) -> dict[str, object]:
        payload: dict[str, object] = {}
        if self.xdpi is not None:
            payload["xdpi"] = self.xdpi
        if self.ydpi is not None:
            payload["ydpi"] = self.ydpi
        if self.orientation is not None:
            payload["orientation"] = self.orientation
        if self.paper_size_code is not None:
            payload["paper_size_code"] = self.paper_size_code
        if self.paper_width_mm is not None:
            payload["paper_width_mm"] = round(self.paper_width_mm, 2)
        if self.paper_length_mm is not None:
            payload["paper_length_mm"] = round(self.paper_length_mm, 2)
        if self.form_name:
            payload["form_name"] = self.form_name
        payload["devmode_base64"] = self.devmode_base64
        return payload

    @classmethod
    def from_json_dict(cls, data: dict[str, object]) -> PrinterDriverSettings | None:
        raw_b64 = data.get("devmode_base64")
        if not isinstance(raw_b64, str) or not raw_b64.strip():
            return None
        candidate_b64 = raw_b64.strip()
        try:
            decoded = base64.b64decode(candidate_b64.encode("ascii"), validate=True)
        except Exception:
            return None
        if len(decoded) < 72:
            return None

        def _opt_int(key: str) -> int | None:
            val = data.get(key)
            return int(val) if isinstance(val, int) and not isinstance(val, bool) else None

        def _opt_float(key: str) -> float | None:
            val = data.get(key)
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                return float(val)
            return None

        def _opt_str(key: str) -> str | None:
            val = data.get(key)
            return val.strip() if isinstance(val, str) and val.strip() else None

        return cls(
            devmode_base64=candidate_b64,
            xdpi=_opt_int("xdpi"),
            ydpi=_opt_int("ydpi"),
            orientation=_opt_str("orientation"),
            paper_size_code=_opt_int("paper_size_code"),
            paper_width_mm=_opt_float("paper_width_mm"),
            paper_length_mm=_opt_float("paper_length_mm"),
            form_name=_opt_str("form_name"),
        )


@dataclass(frozen=True)
class AppConfig:
    """Persisted user GUI configuration stored in %APPDATA%\\PhotoCalendar\\config.json."""

    country_region: str = DEFAULT_CALENDAR_LOCATION
    layout: str = DEFAULT_LAYOUT_NAME
    printer: str = PLACEHOLDER_PRINTER
    printer_settings: dict[str, PrinterDriverSettings] = field(default_factory=dict)
    printer_colour_profile: str = PLACEHOLDER_PROFILE
    rendering_intent_images: str = DEFAULT_IMAGE_RENDERING_INTENT
    black_point_compensation: bool = DEFAULT_BLACK_POINT_COMPENSATION
    ghostscript_path: str = PLACEHOLDER_GHOSTSCRIPT


def _is_placeholder_or_empty(value: str, placeholder: str) -> bool:
    normalized_val = " ".join(value.strip().split()).lower()
    normalized_ph = " ".join(placeholder.strip().split()).lower()
    return not normalized_val or normalized_val == normalized_ph


def load_app_config(config_path: Path = CONFIG_FILE_PATH) -> AppConfig:
    """Load GUI settings from config.json if it exists; otherwise return first-run defaults."""
    defaults = AppConfig()
    try:
        if not config_path.is_file():
            return defaults
        raw_data = json.loads(config_path.read_text(encoding="utf-8"))
        if not isinstance(raw_data, dict):
            raise ValueError("Root JSON value must be an object.")
    except Exception as exc:
        LOGGER.warning("Could not read '%s' (%s); falling back to defaults.", config_path, exc)
        return defaults

    def _read_choice(key: str, allowed: tuple[str, ...], fallback: str) -> str:
        val = raw_data.get(key)
        if isinstance(val, str) and val in allowed:
            return val
        return fallback

    def _read_text_or_placeholder(key: str, placeholder: str) -> str:
        val = raw_data.get(key)
        if isinstance(val, str):
            stripped = val.strip()
            if not _is_placeholder_or_empty(stripped, placeholder):
                return stripped
        return placeholder

    raw_bpc = raw_data.get("black_point_compensation")
    bpc = raw_bpc if isinstance(raw_bpc, bool) else defaults.black_point_compensation

    parsed_printer_settings: dict[str, PrinterDriverSettings] = {}
    raw_ps = raw_data.get("printer_settings")
    if isinstance(raw_ps, dict):
        for p_name, p_val in raw_ps.items():
            if isinstance(p_name, str) and p_name.strip() and isinstance(p_val, dict):
                entry = PrinterDriverSettings.from_json_dict(p_val)
                if entry is not None:
                    parsed_printer_settings[p_name.strip()] = entry

    return AppConfig(
        country_region=_read_choice("country_region", COUNTRY_OPTIONS, defaults.country_region),
        layout=_read_choice("layout", LAYOUT_OPTIONS, defaults.layout),
        printer=_read_text_or_placeholder("printer", PLACEHOLDER_PRINTER),
        printer_settings=parsed_printer_settings,
        printer_colour_profile=_read_text_or_placeholder(
            "printer_colour_profile", PLACEHOLDER_PROFILE
        ),
        rendering_intent_images=_read_choice(
            "rendering_intent_images",
            IMAGE_RENDERING_INTENT_OPTIONS,
            defaults.rendering_intent_images,
        ),
        black_point_compensation=bpc,
        ghostscript_path=_read_text_or_placeholder("ghostscript_path", PLACEHOLDER_GHOSTSCRIPT),
    )


def save_app_config(config: AppConfig, config_path: Path = CONFIG_FILE_PATH) -> None:
    """Persist current GUI settings (including serialized printer DEVMODEs) to config.json."""
    payload = {
        "country_region": config.country_region,
        "layout": config.layout,
        "printer": config.printer,
        "printer_settings": {
            p_name: p_entry.to_json_dict()
            for p_name, p_entry in config.printer_settings.items()
        },
        "printer_colour_profile": config.printer_colour_profile,
        "rendering_intent_images": config.rendering_intent_images,
        "black_point_compensation": config.black_point_compensation,
        "ghostscript_path": config.ghostscript_path,
    }
    try:
        config_path.parent.mkdir(parents=True, exist_ok=True)
        config_path.write_text(
            json.dumps(payload, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
    except Exception as exc:
        LOGGER.warning("Could not save configuration to '%s': %s", config_path, exc)


# ==============================================================================
# Calendar Year, Slot Filename Parsing, & Bavarian Bank Holiday Helpers
# ==============================================================================

def determine_target_calendar_year(today: datetime.date | None = None) -> int:
    """Determine target calendar year: Jan–Jun -> current year; Jul–Dec -> current year + 1."""
    ref_date = datetime.date.today() if today is None else today
    if 1 <= ref_date.month <= 6:
        return ref_date.year
    return ref_date.year + 1


def extract_slot_from_filename(path: Path | str) -> int | None:
    """Extract slot 1..13 from filename stem matching month01..month13 / month_01 / month-01.

    Returns None if no valid slot token is found or if multiple distinct slot tokens make the
    filename ambiguous.
    """
    stem = Path(path).stem
    matches = SLOT_FILENAME_PATTERN.findall(stem)
    if not matches:
        return None
    distinct_slots = {int(token) for token in matches}
    if len(distinct_slots) != 1:
        return None
    return next(iter(distinct_slots))


def is_sunday_or_bankholiday(d: datetime.date) -> bool:
    """Return True if d is a Sunday or a Bavarian bank holiday."""
    if isinstance(d, datetime.datetime):
        d = d.date()

    # 1. Sundays (also covers Easter Sunday +0 and Whit Sunday +49)
    if d.weekday() == 6:
        return True

    # 2. Fixed Bavarian bank holidays
    if (d.month, d.day) in {
        (1, 1),    # Neujahr
        (1, 6),    # Heilige Drei Könige
        (5, 1),    # Tag der Arbeit
        (8, 15),   # Mariä Himmelfahrt
        (10, 3),   # Tag der Deutschen Einheit
        (11, 1),   # Allerheiligen
        (12, 25),  # 1. Weihnachtsfeiertag
        (12, 26),  # 2. Weihnachtsfeiertag
    }:
        return True

    # 3. Movable Bavarian bank holidays (earliest: Mar 20, latest: Jun 24)
    if not (3 <= d.month <= 6):
        return False

    # Gregorian Easter (Oudin's algorithm, identical to dateutil.easter)
    y = d.year
    g = y % 19
    c = y // 100
    h = (c - c // 4 - (8 * c + 13) // 25 + 19 * g + 15) % 30
    i = h - (h // 28) * (1 - (h // 28) * (29 // (h + 1)) * ((21 - g) // 11))
    j = (y + y // 4 + i + 2 - c + c // 4) % 7
    p = i - j
    easter_day = 1 + (p + 27 + (p + 6) // 40) % 31
    easter_month = 3 + (p + 26) // 30
    easter = datetime.date(y, easter_month, easter_day)

    # Karfreitag (-2), Ostersonntag (0), Ostermontag (1), Christi Himmelfahrt (39),
    # Pfingstsonntag (49), Pfingstmontag (50), Fronleichnam (60)
    return (d - easter).days in {-2, 0, 1, 39, 49, 50, 60}


# ==============================================================================
# Windows Printer Enumeration, DEVMODEW Configuration, & GDI Printing
# ==============================================================================

_PRINTER_ENUM_LOCAL = 0x00000002
_PRINTER_ENUM_CONNECTIONS = 0x00000004
_DM_OUT_BUFFER = 0x0002
_DM_IN_PROMPT = 0x0004
_DM_IN_BUFFER = 0x0008
_IDOK = 1
_IDCANCEL = 2
_GDI_HORZRES = 8
_GDI_VERTRES = 10
_GDI_LOGPIXELSX = 88
_GDI_LOGPIXELSY = 90
_GDI_PHYSICALWIDTH = 110
_GDI_PHYSICALHEIGHT = 111
_GDI_PHYSICALOFFSETX = 112
_GDI_PHYSICALOFFSETY = 113
_GDI_ICM_OFF = 1
_GDI_BI_RGB = 0
_GDI_DIB_RGB_COLORS = 0
_GDI_SRCCOPY = 0x00CC0020
_GDI_ERROR = -1
_PAGE_FIT_TOLERANCE_PX = 2
_PRINT_BAND_ROWS = 512


class PrinterPageFitError(Exception):
    """Raised when a calendar sheet does not fit the selected printer's printable area."""


class PrintCancelledError(Exception):
    """Raised when an in-flight Windows GDI print job is cancelled by the user."""


class _DOCINFOW(ctypes.Structure):
    """Win32 DOCINFOW structure passed to StartDocW."""

    _fields_ = [
        ("cbSize", ctypes.c_int),
        ("lpszDocName", wintypes.LPCWSTR),
        ("lpszOutput", wintypes.LPCWSTR),
        ("lpszDatatype", wintypes.LPCWSTR),
        ("fwType", wintypes.DWORD),
    ]


class _BITMAPINFOHEADER(ctypes.Structure):
    """Win32 40-byte BITMAPINFOHEADER structure for top-down 24-bit BGR StretchDIBits bands."""

    _fields_ = [
        ("biSize", wintypes.DWORD),
        ("biWidth", wintypes.LONG),
        ("biHeight", wintypes.LONG),
        ("biPlanes", wintypes.WORD),
        ("biBitCount", wintypes.WORD),
        ("biCompression", wintypes.DWORD),
        ("biSizeImage", wintypes.DWORD),
        ("biXPelsPerMeter", wintypes.LONG),
        ("biYPelsPerMeter", wintypes.LONG),
        ("biClrUsed", wintypes.DWORD),
        ("biClrImportant", wintypes.DWORD),
    ]


class _PRINTER_INFO_4W(ctypes.Structure):
    """Win32 PRINTER_INFO_4W structure for fast registry-backed local & connection enumeration."""

    _fields_ = [
        ("pPrinterName", wintypes.LPWSTR),
        ("pServerName", wintypes.LPWSTR),
        ("Attributes", wintypes.DWORD),
    ]


class _DEVMODEW_HEAD(ctypes.Structure):
    """Standard 220-byte Win32 Unicode DEVMODEW public header (followed by dmDriverExtra bytes)."""

    _fields_ = [
        ("dmDeviceName", wintypes.WCHAR * 32),
        ("dmSpecVersion", wintypes.WORD),
        ("dmDriverVersion", wintypes.WORD),
        ("dmSize", wintypes.WORD),
        ("dmDriverExtra", wintypes.WORD),
        ("dmFields", wintypes.DWORD),
        ("dmOrientation", ctypes.c_short),
        ("dmPaperSize", ctypes.c_short),
        ("dmPaperLength", ctypes.c_short),
        ("dmPaperWidth", ctypes.c_short),
        ("dmScale", ctypes.c_short),
        ("dmCopies", ctypes.c_short),
        ("dmDefaultSource", ctypes.c_short),
        ("dmPrintQuality", ctypes.c_short),
        ("dmColor", ctypes.c_short),
        ("dmDuplex", ctypes.c_short),
        ("dmYResolution", ctypes.c_short),
        ("dmTTOption", ctypes.c_short),
        ("dmCollate", ctypes.c_short),
        ("dmFormName", wintypes.WCHAR * 32),
        ("dmLogPixels", wintypes.WORD),
        ("dmBitsPerPel", wintypes.DWORD),
        ("dmPelsWidth", wintypes.DWORD),
        ("dmPelsHeight", wintypes.DWORD),
        ("dmDisplayFlags", wintypes.DWORD),
        ("dmDisplayFrequency", wintypes.DWORD),
        ("dmICMMethod", wintypes.DWORD),
        ("dmICMIntent", wintypes.DWORD),
        ("dmMediaType", wintypes.DWORD),
        ("dmDitherType", wintypes.DWORD),
        ("dmReserved1", wintypes.DWORD),
        ("dmReserved2", wintypes.DWORD),
        ("dmPanningWidth", wintypes.DWORD),
        ("dmPanningHeight", wintypes.DWORD),
    ]


def _parse_devmode_head(devmode_bytes: bytes) -> _DEVMODEW_HEAD:
    head_size = ctypes.sizeof(_DEVMODEW_HEAD)
    padded = devmode_bytes[:head_size].ljust(head_size, b"\x00")
    return _DEVMODEW_HEAD.from_buffer_copy(padded)


def _extract_dpi_from_devmode_head(head: _DEVMODEW_HEAD) -> PrinterDpi | None:
    if head.dmPrintQuality > 0:
        xdpi = int(head.dmPrintQuality)
        ydpi = int(head.dmYResolution) if head.dmYResolution > 0 else xdpi
        return PrinterDpi(xdpi=xdpi, ydpi=ydpi)
    if head.dmYResolution > 0:
        res = int(head.dmYResolution)
        return PrinterDpi(xdpi=res, ydpi=res)
    if head.dmLogPixels > 0:
        res = int(head.dmLogPixels)
        return PrinterDpi(xdpi=res, ydpi=res)
    return None


_WINSPOOL_GDI32_CACHE: tuple[ctypes.WinDLL, ctypes.WinDLL] | None = None


def _get_winspool_and_gdi32() -> tuple[ctypes.WinDLL, ctypes.WinDLL]:
    global _WINSPOOL_GDI32_CACHE
    if _WINSPOOL_GDI32_CACHE is not None:
        return _WINSPOOL_GDI32_CACHE

    if sys.platform != "win32":
        raise RuntimeError("Windows printer configuration requires Windows (win32).")

    winspool = ctypes.WinDLL("winspool.drv", use_last_error=True)
    winspool.EnumPrintersW.argtypes = [
        wintypes.DWORD,
        wintypes.LPWSTR,
        wintypes.DWORD,
        wintypes.LPVOID,
        wintypes.DWORD,
        ctypes.POINTER(wintypes.DWORD),
        ctypes.POINTER(wintypes.DWORD),
    ]
    winspool.EnumPrintersW.restype = wintypes.BOOL
    winspool.OpenPrinterW.argtypes = [
        wintypes.LPCWSTR,
        ctypes.POINTER(wintypes.HANDLE),
        wintypes.LPVOID,
    ]
    winspool.OpenPrinterW.restype = wintypes.BOOL
    winspool.ClosePrinter.argtypes = [wintypes.HANDLE]
    winspool.ClosePrinter.restype = wintypes.BOOL
    winspool.DocumentPropertiesW.argtypes = [
        wintypes.HWND,
        wintypes.HANDLE,
        wintypes.LPCWSTR,
        wintypes.LPVOID,
        wintypes.LPVOID,
        wintypes.DWORD,
    ]
    winspool.DocumentPropertiesW.restype = ctypes.c_long

    gdi32 = ctypes.WinDLL("gdi32.dll", use_last_error=True)
    gdi32.CreateDCW.argtypes = [
        wintypes.LPCWSTR,
        wintypes.LPCWSTR,
        wintypes.LPCWSTR,
        wintypes.LPVOID,
    ]
    gdi32.CreateDCW.restype = wintypes.HDC
    gdi32.GetDeviceCaps.argtypes = [wintypes.HDC, ctypes.c_int]
    gdi32.GetDeviceCaps.restype = ctypes.c_int
    gdi32.DeleteDC.argtypes = [wintypes.HDC]
    gdi32.DeleteDC.restype = wintypes.BOOL
    gdi32.SetICMMode.argtypes = [wintypes.HDC, ctypes.c_int]
    gdi32.SetICMMode.restype = ctypes.c_int
    gdi32.StartDocW.argtypes = [wintypes.HDC, ctypes.POINTER(_DOCINFOW)]
    gdi32.StartDocW.restype = ctypes.c_int
    gdi32.StartPage.argtypes = [wintypes.HDC]
    gdi32.StartPage.restype = ctypes.c_int
    gdi32.EndPage.argtypes = [wintypes.HDC]
    gdi32.EndPage.restype = ctypes.c_int
    gdi32.EndDoc.argtypes = [wintypes.HDC]
    gdi32.EndDoc.restype = ctypes.c_int
    gdi32.AbortDoc.argtypes = [wintypes.HDC]
    gdi32.AbortDoc.restype = ctypes.c_int
    gdi32.StretchDIBits.argtypes = [
        wintypes.HDC,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        wintypes.LPVOID,
        ctypes.POINTER(_BITMAPINFOHEADER),
        wintypes.UINT,
        wintypes.DWORD,
    ]
    gdi32.StretchDIBits.restype = ctypes.c_int
    _WINSPOOL_GDI32_CACHE = (winspool, gdi32)
    return _WINSPOOL_GDI32_CACHE


def _read_printer_page_metrics_from_dc(
    gdi32: ctypes.WinDLL,
    hdc: int,
    printer_name: str,
) -> PrinterPageMetrics:
    """Query DPI, physical page size, printable area, and hardware offsets from an open Printer DC."""
    xdpi = int(gdi32.GetDeviceCaps(hdc, _GDI_LOGPIXELSX))
    ydpi = int(gdi32.GetDeviceCaps(hdc, _GDI_LOGPIXELSY))
    phys_w = int(gdi32.GetDeviceCaps(hdc, _GDI_PHYSICALWIDTH))
    phys_h = int(gdi32.GetDeviceCaps(hdc, _GDI_PHYSICALHEIGHT))
    horz_res = int(gdi32.GetDeviceCaps(hdc, _GDI_HORZRES))
    vert_res = int(gdi32.GetDeviceCaps(hdc, _GDI_VERTRES))
    off_x = int(gdi32.GetDeviceCaps(hdc, _GDI_PHYSICALOFFSETX))
    off_y = int(gdi32.GetDeviceCaps(hdc, _GDI_PHYSICALOFFSETY))

    if xdpi <= 0 or ydpi <= 0 or phys_w <= 0 or phys_h <= 0 or horz_res <= 0 or vert_res <= 0:
        raise RuntimeError(
            f"Printer '{printer_name}' returned invalid GDI device capabilities "
            f"(DPI={xdpi}x{ydpi}, physical={phys_w}x{phys_h}, printable={horz_res}x{vert_res})."
        )
    return PrinterPageMetrics(
        dpi=PrinterDpi(xdpi=xdpi, ydpi=ydpi),
        physical_width_px=phys_w,
        physical_height_px=phys_h,
        printable_width_px=horz_res,
        printable_height_px=vert_res,
        offset_x_px=off_x,
        offset_y_px=off_y,
    )


def _try_center_image_on_page(
    metrics: PrinterPageMetrics,
    img_w: int,
    img_h: int,
    rotation_deg: int,
) -> PageFitPlacement | None:
    """Check whether (img_w x img_h) physically centered fits within the printable area (±2 px)."""
    raw_x = round((metrics.physical_width_px - img_w) / 2.0) - metrics.offset_x_px
    raw_y = round((metrics.physical_height_px - img_h) / 2.0) - metrics.offset_y_px
    tol = _PAGE_FIT_TOLERANCE_PX

    if (
        raw_x >= -tol
        and raw_y >= -tol
        and (raw_x + img_w) <= (metrics.printable_width_px + tol)
        and (raw_y + img_h) <= (metrics.printable_height_px + tol)
    ):
        max_x = max(0, metrics.printable_width_px - img_w)
        max_y = max(0, metrics.printable_height_px - img_h)
        clamped_x = min(max(raw_x, 0), max_x)
        clamped_y = min(max(raw_y, 0), max_y)
        return PageFitPlacement(
            rotation_deg=rotation_deg,
            placed_width_px=img_w,
            placed_height_px=img_h,
            x_px=clamped_x,
            y_px=clamped_y,
            raw_x_px=raw_x,
            raw_y_px=raw_y,
        )
    return None


def check_image_fits_printer_page(
    metrics: PrinterPageMetrics,
    tiff_width_px: int,
    tiff_height_px: int,
    *,
    printer_name: str,
    context_label: str = "Calendar sheet",
) -> PageFitPlacement:
    """Verify 0° (as-is) or 90° clockwise centered fit on the printer page; raise PrinterPageFitError if neither fits."""
    fit_0 = _try_center_image_on_page(metrics, tiff_width_px, tiff_height_px, rotation_deg=0)
    if fit_0 is not None:
        return fit_0

    asymmetric_note = ""
    if metrics.dpi.xdpi == metrics.dpi.ydpi:
        fit_90 = _try_center_image_on_page(metrics, tiff_height_px, tiff_width_px, rotation_deg=90)
        if fit_90 is not None:
            return fit_90
    else:
        asymmetric_note = (
            f"\nNote: 90° clockwise post-rasterization rotation is unavailable because the printer "
            f"uses asymmetric resolution ({metrics.dpi.xdpi} × {metrics.dpi.ydpi} dpi)."
        )

    req_w_mm = tiff_width_px * 25.4 / metrics.dpi.xdpi
    req_h_mm = tiff_height_px * 25.4 / metrics.dpi.ydpi
    raise PrinterPageFitError(
        f"{context_label} does not fit on the configured page of printer '{printer_name}' "
        f"(neither unrotated 0° nor rotated 90° clockwise).\n\n"
        f"Required image size:\n"
        f"  {req_w_mm:.1f} × {req_h_mm:.1f} mm "
        f"({tiff_width_px} × {tiff_height_px} px at {metrics.dpi.display_label})\n\n"
        f"Printer physical page size:\n"
        f"  {metrics.physical_width_mm:.1f} × {metrics.physical_height_mm:.1f} mm "
        f"({metrics.physical_width_px} × {metrics.physical_height_px} px)\n\n"
        f"Printer printable area:\n"
        f"  {metrics.printable_width_mm:.1f} × {metrics.printable_height_mm:.1f} mm "
        f"({metrics.printable_width_px} × {metrics.printable_height_px} px)\n"
        f"  Hardware margins (left, top): {metrics.offset_x_px} px, {metrics.offset_y_px} px"
        f"{asymmetric_note}\n\n"
        f"Please click 'Printer Settings' to select a larger paper size and try again."
    )


def query_printer_page_metrics_and_settings(
    printer_name: str,
    saved_devmode_bytes: bytes | None = None,
) -> tuple[PrinterPageMetrics, bytes, PrinterDriverSettings]:
    """Validate DEVMODEW, open a GDI Printer DC, and return (PrinterPageMetrics, devmode_bytes, PrinterDriverSettings)."""
    winspool, gdi32 = _get_winspool_and_gdi32()
    h_printer = wintypes.HANDLE()
    ctypes.set_last_error(0)
    if not winspool.OpenPrinterW(printer_name, ctypes.byref(h_printer), None):
        err = ctypes.get_last_error()
        raise RuntimeError(
            f"Could not open Windows printer '{printer_name}' (Win32 error {err})."
        )

    try:
        validated_bytes, _cb = _validate_or_default_devmode_bytes(
            winspool, h_printer, printer_name, saved_devmode_bytes
        )
    finally:
        winspool.ClosePrinter(h_printer)

    dev_buf = ctypes.create_string_buffer(validated_bytes, len(validated_bytes))
    ctypes.set_last_error(0)
    hdc = gdi32.CreateDCW("WINSPOOL", printer_name, None, dev_buf)
    if not hdc:
        err = ctypes.get_last_error()
        raise RuntimeError(
            f"Could not create Windows GDI Printer DC for '{printer_name}' (Win32 error {err})."
        )
    try:
        metrics = _read_printer_page_metrics_from_dc(gdi32, hdc, printer_name)
    finally:
        gdi32.DeleteDC(hdc)

    settings = _build_printer_driver_settings(validated_bytes, metrics.dpi)
    return metrics, validated_bytes, settings


def _append_print_log_entry(
    log_path: Path,
    *,
    tiff_path: Path,
    printer_name: str,
    doc_name: str,
    job_id: int | None,
    metrics: PrinterPageMetrics | None,
    tiff_width_px: int | None,
    tiff_height_px: int | None,
    placement: PageFitPlacement | None,
    status: str,
    detail: str | None = None,
) -> None:
    """Append a timestamped Windows GDI printing log entry to calendar.log."""
    timestamp = datetime.datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %z")
    lines = [
        "=" * 80,
        f"[{timestamp}] GDI Printing: {tiff_path.name}",
        f"Printer: {printer_name}",
        f"Spooler job name: {doc_name}",
        f"Spooler job ID: {job_id if job_id is not None else 'N/A'}",
    ]
    if metrics is not None:
        lines.extend([
            f"Queried DPI: {metrics.dpi.xdpi} x {metrics.dpi.ydpi} dpi",
            (
                f"Physical page: {metrics.physical_width_px} x {metrics.physical_height_px} px "
                f"({metrics.physical_width_mm:.2f} x {metrics.physical_height_mm:.2f} mm)"
            ),
            (
                f"Printable area: {metrics.printable_width_px} x {metrics.printable_height_px} px "
                f"({metrics.printable_width_mm:.2f} x {metrics.printable_height_mm:.2f} mm), "
                f"hardware offsets: ({metrics.offset_x_px}, {metrics.offset_y_px}) px"
            ),
        ])
    if tiff_width_px is not None and tiff_height_px is not None:
        lines.append(f"TIFF dimensions: {tiff_width_px} x {tiff_height_px} px (24-bit RGB)")
    if placement is not None:
        lines.append(f"Orientation: {placement.orientation_label}")
        lines.append(
            f"Centered placement (printable coords): x={placement.x_px}, y={placement.y_px} px "
            f"(placed {placement.placed_width_px} x {placement.placed_height_px} px; "
            f"raw centered: x={placement.raw_x_px}, y={placement.raw_y_px})"
        )
    lines.append(f"Status: {status}")
    if detail:
        lines.append("-" * 80)
        lines.append(detail.rstrip())
    lines.append("")

    _append_raw_calendar_log_block(log_path, "\n".join(lines) + "\n")


def print_tiff_to_windows_printer(
    *,
    printer_name: str,
    devmode_bytes: bytes,
    tiff_path: Path,
    calendar_year: int,
    log_path: Path | None = None,
    cancel_event: threading.Event | None = None,
) -> PrintJobResult:
    """Print an 8-bit/channel RGB TIFF in a dedicated Windows GDI print job with 1:1 banded blitting."""
    resolved_log_path = (
        tiff_path.parent / CALENDAR_LOG_FILENAME if log_path is None else log_path
    )
    doc_name = f"Photo Calendar {calendar_year} - {tiff_path.name}"

    if cancel_event is not None and cancel_event.is_set():
        raise PrintCancelledError()

    if not tiff_path.is_file():
        raise FileNotFoundError(f"Rasterized TIFF file does not exist on disk: {tiff_path}")

    rgb_arr = tifffile.imread(tiff_path)
    if rgb_arr.ndim != 3 or rgb_arr.shape[2] != 3 or rgb_arr.dtype != np.uint8:
        raise ValueError(
            f"Expected 8-bit/channel 3-channel RGB TIFF for GDI printing '{tiff_path.name}'; "
            f"got shape={rgb_arr.shape}, dtype={rgb_arr.dtype}."
        )
    tiff_h_px = int(rgb_arr.shape[0])
    tiff_w_px = int(rgb_arr.shape[1])

    _winspool, gdi32 = _get_winspool_and_gdi32()
    dev_buf = ctypes.create_string_buffer(devmode_bytes, len(devmode_bytes))
    ctypes.set_last_error(0)
    hdc = gdi32.CreateDCW("WINSPOOL", printer_name, None, dev_buf)
    if not hdc:
        err = ctypes.get_last_error()
        err_msg = f"CreateDCW failed for printer '{printer_name}' (Win32 error {err})."
        _append_print_log_entry(
            resolved_log_path,
            tiff_path=tiff_path,
            printer_name=printer_name,
            doc_name=doc_name,
            job_id=None,
            metrics=None,
            tiff_width_px=tiff_w_px,
            tiff_height_px=tiff_h_px,
            placement=None,
            status="FAILED",
            detail=err_msg,
        )
        raise RuntimeError(err_msg)

    metrics: PrinterPageMetrics | None = None
    placement: PageFitPlacement | None = None
    job_id: int | None = None
    doc_started = False

    try:
        metrics = _read_printer_page_metrics_from_dc(gdi32, hdc, printer_name)
        placement = check_image_fits_printer_page(
            metrics,
            tiff_w_px,
            tiff_h_px,
            printer_name=printer_name,
            context_label=f"Rasterized TIFF '{tiff_path.name}'",
        )

        # Rotate 90° clockwise in memory when required
        if placement.rotation_deg == 90:
            rgb_to_print = np.rot90(rgb_arr, k=-1)
        else:
            rgb_to_print = rgb_arr

        placed_h = int(rgb_to_print.shape[0])
        placed_w = int(rgb_to_print.shape[1])
        if placed_w != placement.placed_width_px or placed_h != placement.placed_height_px:
            raise RuntimeError(
                f"Internal rotated dimension mismatch: got {placed_w}x{placed_h}, "
                f"expected {placement.placed_width_px}x{placement.placed_height_px}."
            )

        # Disable Windows ICM because Ghostscript already converted to the printer's ICC profile
        ctypes.set_last_error(0)
        icm_rc = int(gdi32.SetICMMode(hdc, _GDI_ICM_OFF))
        if icm_rc == 0:
            LOGGER.warning(
                "SetICMMode(ICM_OFF) returned 0 for printer '%s' (Win32 error %d); continuing.",
                printer_name,
                ctypes.get_last_error(),
            )

        doc_info = _DOCINFOW(
            cbSize=ctypes.sizeof(_DOCINFOW),
            lpszDocName=doc_name,
            lpszOutput=None,
            lpszDatatype=None,
            fwType=0,
        )
        ctypes.set_last_error(0)
        raw_job_id = int(gdi32.StartDocW(hdc, ctypes.byref(doc_info)))
        if raw_job_id <= 0:
            err = ctypes.get_last_error()
            raise RuntimeError(
                f"StartDocW failed for '{tiff_path.name}' on '{printer_name}' "
                f"(rc={raw_job_id}, Win32 error {err})."
            )
        job_id = raw_job_id
        doc_started = True

        ctypes.set_last_error(0)
        sp_rc = int(gdi32.StartPage(hdc))
        if sp_rc <= 0:
            err = ctypes.get_last_error()
            raise RuntimeError(
                f"StartPage failed for '{tiff_path.name}' on '{printer_name}' "
                f"(rc={sp_rc}, Win32 error {err})."
            )

        # 1:1 device-pixel banded top-down 24-bit BGR DIB blit (4-byte DWORD-aligned row stride)
        row_bytes = placed_w * 3
        stride = (row_bytes + 3) & ~3
        x_ppm = round(metrics.dpi.xdpi / 0.0254)
        y_ppm = round(metrics.dpi.ydpi / 0.0254)

        for row_start in range(0, placed_h, _PRINT_BAND_ROWS):
            if cancel_event is not None and cancel_event.is_set():
                raise PrintCancelledError()

            row_end = min(row_start + _PRINT_BAND_ROWS, placed_h)
            band_h = row_end - row_start
            band_bgr = rgb_to_print[row_start:row_end, :, ::-1]

            if stride == row_bytes:
                band_buf = np.ascontiguousarray(band_bgr, dtype=np.uint8)
            else:
                band_buf = np.zeros((band_h, stride), dtype=np.uint8)
                band_buf[:, :row_bytes] = band_bgr.reshape(band_h, row_bytes)

            bmi = _BITMAPINFOHEADER(
                biSize=ctypes.sizeof(_BITMAPINFOHEADER),
                biWidth=placed_w,
                biHeight=-band_h,  # negative = top-down DIB
                biPlanes=1,
                biBitCount=24,
                biCompression=_GDI_BI_RGB,
                biSizeImage=stride * band_h,
                biXPelsPerMeter=x_ppm,
                biYPelsPerMeter=y_ppm,
                biClrUsed=0,
                biClrImportant=0,
            )

            ctypes.set_last_error(0)
            copied = int(
                gdi32.StretchDIBits(
                    hdc,
                    placement.x_px,
                    placement.y_px + row_start,
                    placed_w,
                    band_h,
                    0,
                    0,
                    placed_w,
                    band_h,
                    band_buf.ctypes.data,
                    ctypes.byref(bmi),
                    _GDI_DIB_RGB_COLORS,
                    _GDI_SRCCOPY,
                )
            )
            if copied <= 0 or copied == _GDI_ERROR:
                err = ctypes.get_last_error()
                raise RuntimeError(
                    f"StretchDIBits failed on band rows {row_start}..{row_end} for "
                    f"'{tiff_path.name}' on '{printer_name}' (rc={copied}, Win32 error {err})."
                )

        if cancel_event is not None and cancel_event.is_set():
            raise PrintCancelledError()

        ctypes.set_last_error(0)
        ep_rc = int(gdi32.EndPage(hdc))
        if ep_rc <= 0:
            err = ctypes.get_last_error()
            raise RuntimeError(
                f"EndPage failed for '{tiff_path.name}' on '{printer_name}' "
                f"(rc={ep_rc}, Win32 error {err})."
            )

        ctypes.set_last_error(0)
        ed_rc = int(gdi32.EndDoc(hdc))
        if ed_rc <= 0:
            err = ctypes.get_last_error()
            raise RuntimeError(
                f"EndDoc failed for '{tiff_path.name}' on '{printer_name}' "
                f"(rc={ed_rc}, Win32 error {err})."
            )
        doc_started = False

    except PrintCancelledError:
        if doc_started:
            gdi32.AbortDoc(hdc)
            doc_started = False
        _append_print_log_entry(
            resolved_log_path,
            tiff_path=tiff_path,
            printer_name=printer_name,
            doc_name=doc_name,
            job_id=job_id,
            metrics=metrics,
            tiff_width_px=tiff_w_px,
            tiff_height_px=tiff_h_px,
            placement=placement,
            status="CANCELLED",
            detail="Print job aborted cleanly (AbortDoc) due to user cancellation.",
        )
        raise

    except Exception as exc:
        if doc_started:
            gdi32.AbortDoc(hdc)
            doc_started = False
        _append_print_log_entry(
            resolved_log_path,
            tiff_path=tiff_path,
            printer_name=printer_name,
            doc_name=doc_name,
            job_id=job_id,
            metrics=metrics,
            tiff_width_px=tiff_w_px,
            tiff_height_px=tiff_h_px,
            placement=placement,
            status="FAILED",
            detail=str(exc),
        )
        raise

    finally:
        gdi32.DeleteDC(hdc)

    assert metrics is not None and placement is not None and job_id is not None
    _append_print_log_entry(
        resolved_log_path,
        tiff_path=tiff_path,
        printer_name=printer_name,
        doc_name=doc_name,
        job_id=job_id,
        metrics=metrics,
        tiff_width_px=tiff_w_px,
        tiff_height_px=tiff_h_px,
        placement=placement,
        status="SUCCESS",
    )

    return PrintJobResult(
        job_id=job_id,
        placement=placement,
        status="SUCCESS",
    )


def _query_dpi_from_printer_dc_or_devmode(
    gdi32: ctypes.WinDLL,
    printer_name: str,
    devmode_bytes: bytes,
) -> PrinterDpi:
    """Query horizontal/vertical DPI from a GDI Printer DC, falling back to DEVMODEW header fields."""
    dev_buf = ctypes.create_string_buffer(devmode_bytes, len(devmode_bytes))
    hdc = gdi32.CreateDCW("WINSPOOL", printer_name, None, dev_buf)
    if hdc:
        try:
            xdpi = int(gdi32.GetDeviceCaps(hdc, _GDI_LOGPIXELSX))
            ydpi = int(gdi32.GetDeviceCaps(hdc, _GDI_LOGPIXELSY))
        finally:
            gdi32.DeleteDC(hdc)
        if xdpi > 0 and ydpi > 0:
            return PrinterDpi(xdpi=xdpi, ydpi=ydpi)

    fallback_dpi = _extract_dpi_from_devmode_head(_parse_devmode_head(devmode_bytes))
    if fallback_dpi is not None:
        return fallback_dpi

    raise RuntimeError(
        f"Could not determine a valid DPI resolution from printer driver '{printer_name}'."
    )


def _build_printer_driver_settings(
    devmode_bytes: bytes,
    dpi: PrinterDpi | None,
) -> PrinterDriverSettings:
    head = _parse_devmode_head(devmode_bytes)
    resolved_dpi = dpi if dpi is not None else _extract_dpi_from_devmode_head(head)

    if head.dmOrientation == 1:
        orientation: str | None = "portrait"
    elif head.dmOrientation == 2:
        orientation = "landscape"
    else:
        orientation = None

    paper_size_code = int(head.dmPaperSize) if head.dmPaperSize > 0 else None
    paper_width_mm = round(float(head.dmPaperWidth) / 10.0, 2) if head.dmPaperWidth > 0 else None
    paper_length_mm = round(float(head.dmPaperLength) / 10.0, 2) if head.dmPaperLength > 0 else None
    form_name = head.dmFormName.strip() or None

    return PrinterDriverSettings(
        devmode_base64=base64.b64encode(devmode_bytes).decode("ascii"),
        xdpi=resolved_dpi.xdpi if resolved_dpi is not None else None,
        ydpi=resolved_dpi.ydpi if resolved_dpi is not None else None,
        orientation=orientation,
        paper_size_code=paper_size_code,
        paper_width_mm=paper_width_mm,
        paper_length_mm=paper_length_mm,
        form_name=form_name,
    )


def _validate_or_default_devmode_bytes(
    winspool: ctypes.WinDLL,
    h_printer: wintypes.HANDLE,
    printer_name: str,
    saved_devmode_bytes: bytes | None,
) -> tuple[bytes, int]:
    """Validate saved_devmode_bytes through the printer driver, or obtain default DEVMODEW bytes."""
    ctypes.set_last_error(0)
    cb_needed = int(winspool.DocumentPropertiesW(None, h_printer, printer_name, None, None, 0))
    if cb_needed < 72:
        err = ctypes.get_last_error()
        raise RuntimeError(
            f"Printer driver '{printer_name}' reported an invalid DEVMODE buffer size "
            f"({cb_needed} bytes; Win32 error {err})."
        )

    if saved_devmode_bytes is not None and len(saved_devmode_bytes) >= 72:
        head = _parse_devmode_head(saved_devmode_bytes)
        if head.dmSize >= 72 and int(head.dmSize) + int(head.dmDriverExtra) <= len(saved_devmode_bytes):
            in_size = max(cb_needed, len(saved_devmode_bytes))
            in_buf = ctypes.create_string_buffer(in_size)
            ctypes.memmove(in_buf, saved_devmode_bytes, len(saved_devmode_bytes))
            out_buf = ctypes.create_string_buffer(cb_needed)
            rc = int(
                winspool.DocumentPropertiesW(
                    None,
                    h_printer,
                    printer_name,
                    out_buf,
                    in_buf,
                    _DM_IN_BUFFER | _DM_OUT_BUFFER,
                )
            )
            if rc == _IDOK:
                return out_buf.raw, cb_needed
            LOGGER.warning(
                "Saved DEVMODE for '%s' was not accepted by driver (rc=%d); falling back to defaults.",
                printer_name,
                rc,
            )

    out_buf = ctypes.create_string_buffer(cb_needed)
    ctypes.set_last_error(0)
    rc = int(
        winspool.DocumentPropertiesW(
            None,
            h_printer,
            printer_name,
            out_buf,
            None,
            _DM_OUT_BUFFER,
        )
    )
    if rc != _IDOK:
        err = ctypes.get_last_error()
        raise RuntimeError(
            f"Could not read default DEVMODE settings from printer '{printer_name}' "
            f"(rc={rc}, Win32 error {err})."
        )
    return out_buf.raw, cb_needed


def printer_settings_interactive(
    parent_hwnd: int | None,
    printer_name: str,
    saved_devmode_bytes: bytes | None = None,
) -> tuple[PrinterDriverSettings, PrinterDpi | None] | None:
    """Open the native Windows Printing Preferences dialog and return updated settings (or None on Cancel)."""
    winspool, gdi32 = _get_winspool_and_gdi32()
    h_printer = wintypes.HANDLE()
    ctypes.set_last_error(0)
    if not winspool.OpenPrinterW(printer_name, ctypes.byref(h_printer), None):
        err = ctypes.get_last_error()
        raise RuntimeError(
            f"Could not open Windows printer '{printer_name}' (Win32 error {err})."
        )

    try:
        base_bytes, cb_needed = _validate_or_default_devmode_bytes(
            winspool, h_printer, printer_name, saved_devmode_bytes
        )
        in_buf = ctypes.create_string_buffer(base_bytes, cb_needed)
        out_buf = ctypes.create_string_buffer(cb_needed)
        ctypes.set_last_error(0)
        rc = int(
            winspool.DocumentPropertiesW(
                parent_hwnd or None,
                h_printer,
                printer_name,
                out_buf,
                in_buf,
                _DM_IN_BUFFER | _DM_IN_PROMPT | _DM_OUT_BUFFER,
            )
        )
        if rc == _IDCANCEL:
            return None
        if rc != _IDOK:
            err = ctypes.get_last_error()
            raise RuntimeError(
                f"Printer configuration dialog failed for '{printer_name}' "
                f"(rc={rc}, Win32 error {err})."
            )
        updated_bytes = out_buf.raw
    finally:
        winspool.ClosePrinter(h_printer)

    dpi: PrinterDpi | None = None
    try:
        dpi = _query_dpi_from_printer_dc_or_devmode(gdi32, printer_name, updated_bytes)
    except Exception as exc:
        LOGGER.warning("Could not query GDI DPI after configuring '%s': %s", printer_name, exc)

    settings = _build_printer_driver_settings(updated_bytes, dpi)
    if dpi is None and settings.xdpi and settings.ydpi:
        dpi = PrinterDpi(xdpi=settings.xdpi, ydpi=settings.ydpi)
    return settings, dpi


def enumerate_windows_printers() -> list[str]:
    """Enumerate installed local and network Windows printers via winspool.EnumPrintersW."""
    if sys.platform != "win32":
        return []

    printers: list[str] = []
    seen: set[str] = set()
    flags = _PRINTER_ENUM_LOCAL | _PRINTER_ENUM_CONNECTIONS

    try:
        winspool, _gdi32 = _get_winspool_and_gdi32()
        cb_needed = wintypes.DWORD(0)
        c_returned = wintypes.DWORD(0)
        winspool.EnumPrintersW(
            flags, None, 4, None, 0, ctypes.byref(cb_needed), ctypes.byref(c_returned)
        )
        if cb_needed.value > 0:
            buf = ctypes.create_string_buffer(cb_needed.value)
            ctypes.set_last_error(0)
            ok = winspool.EnumPrintersW(
                flags,
                None,
                4,
                buf,
                cb_needed.value,
                ctypes.byref(cb_needed),
                ctypes.byref(c_returned),
            )
            if not ok:
                raise OSError(
                    f"EnumPrintersW failed (Win32 error {ctypes.get_last_error()})."
                )
            info_array = ctypes.cast(buf, ctypes.POINTER(_PRINTER_INFO_4W))
            for idx in range(int(c_returned.value)):
                raw_name = info_array[idx].pPrinterName
                name = str(raw_name).strip() if raw_name else ""
                if name and name not in seen:
                    printers.append(name)
                    seen.add(name)
    except Exception as exc:
        LOGGER.warning("Could not enumerate Windows printers via winspool.drv: %s", exc)

    return printers


# ==============================================================================
# ICC Profile Header & Description Inspection
# ==============================================================================

_ICC_COLOR_SPACE_MAP: dict[bytes, tuple[int, pikepdf.Name]] = {
    b"RGB ": (3, pikepdf.Name.DeviceRGB),
    b"CMYK": (4, pikepdf.Name.DeviceCMYK),
    b"GRAY": (1, pikepdf.Name.DeviceGray),
}


def _extract_icc_desc_string(profile_bytes: bytes) -> str | None:
    """Extract human-readable description from ICC 'desc' tag (v2 'desc' or v4 'mluc')."""
    if len(profile_bytes) < 132:
        return None

    tag_count = struct.unpack(">I", profile_bytes[128:132])[0]
    table_end = 132 + tag_count * 12
    if len(profile_bytes) < table_end:
        return None

    for idx in range(tag_count):
        entry_off = 132 + idx * 12
        tag_sig = profile_bytes[entry_off : entry_off + 4]
        if tag_sig != b"desc":
            continue

        tag_offset, tag_size = struct.unpack(">II", profile_bytes[entry_off + 4 : entry_off + 12])
        if tag_size < 8 or tag_offset + tag_size > len(profile_bytes):
            return None

        tdata = profile_bytes[tag_offset : tag_offset + tag_size]
        ttype = tdata[0:4]

        if ttype == b"desc" and len(tdata) >= 12:
            ascii_len = struct.unpack(">I", tdata[8:12])[0]
            raw_ascii = tdata[12 : min(len(tdata), 12 + ascii_len)]
            text = raw_ascii.split(b"\x00", 1)[0].decode("latin-1", errors="replace").strip()
            if text:
                return text

        elif ttype == b"mluc" and len(tdata) >= 16:
            num_records, rec_size = struct.unpack(">II", tdata[8:16])
            if rec_size >= 12 and num_records > 0:
                fallback_text: str | None = None
                for rec_idx in range(num_records):
                    rec_off = 16 + rec_idx * rec_size
                    if rec_off + 12 > len(tdata):
                        break
                    locale = tdata[rec_off : rec_off + 4]
                    str_len, str_off = struct.unpack(">II", tdata[rec_off + 4 : rec_off + 12])
                    if str_off + str_len <= len(tdata):
                        candidate = (
                            tdata[str_off : str_off + str_len]
                            .decode("utf-16-be", errors="replace")
                            .rstrip("\x00")
                            .strip()
                        )
                        if candidate:
                            if locale == b"enUS":
                                return candidate
                            if fallback_text is None:
                                fallback_text = candidate
                if fallback_text:
                    return fallback_text

        elif ttype == b"text":
            text = tdata[8:].split(b"\x00", 1)[0].decode("latin-1", errors="replace").strip()
            if text:
                return text

    return None


def inspect_icc_profile(profile_bytes: bytes, fallback_name: str) -> ICCProfileInfo:
    """Validate an ICC profile's 128-byte header and map its color space dynamically."""
    if len(profile_bytes) < 128:
        raise ValueError(
            f"ICC profile '{fallback_name}' is truncated ({len(profile_bytes)} bytes; expected >= 128 bytes)."
        )

    if profile_bytes[36:40] != b"acsp":
        raise ValueError(
            f"ICC profile '{fallback_name}' is missing required 'acsp' signature at header bytes 36..40 "
            f"(found {profile_bytes[36:40]!r})."
        )

    cs_bytes = profile_bytes[16:20]
    if cs_bytes not in _ICC_COLOR_SPACE_MAP:
        cs_label = cs_bytes.decode("ascii", errors="replace")
        raise ValueError(
            f"Unsupported ICC color space signature '{cs_label}' in '{fallback_name}' "
            f"(supported: 'RGB ', 'CMYK', 'GRAY')."
        )

    num_components, alternate_space = _ICC_COLOR_SPACE_MAP[cs_bytes]
    description = _extract_icc_desc_string(profile_bytes) or fallback_name

    return ICCProfileInfo(
        raw_bytes=profile_bytes,
        color_space_sig=cs_bytes.decode("ascii"),
        num_components=num_components,
        alternate_space=alternate_space,
        description=description,
    )


# ==============================================================================
# Lossless JPEG & 8/16-Bit TIFF Validation and Extraction
# ==============================================================================

_TIFF_PHOTOMETRIC_LABELS: dict[int, str] = {
    0: "WhiteIsZero (Grayscale)",
    1: "BlackIsZero (Grayscale)",
    2: "RGB",
    3: "Palette / Indexed",
    4: "Transparency Mask",
    5: "Separated (CMYK)",
    6: "YCbCr",
    8: "CIELab",
    9: "ICCLab",
    10: "ITULab",
}


def _validate_jpeg_image(image_path: Path) -> ValidatedInputImage:
    """Validate an 8-bit 3-channel RGB JPEG and retain raw DCT bytes without re-encoding."""
    raw_jpeg_bytes = image_path.read_bytes()
    try:
        with Image.open(io.BytesIO(raw_jpeg_bytes)) as img:
            detected_format = img.format
            img_w_px, img_h_px = img.size
            img_mode = img.mode
            raw_img_icc = img.info.get("icc_profile")
    except Exception as exc:
        raise ValueError(f"Could not read JPEG file '{image_path.name}': {exc}") from exc

    if detected_format != "JPEG":
        raise ValueError(
            f"File '{image_path.name}' has extension '{image_path.suffix}', "
            f"but its stream format is {detected_format!r} (expected JPEG)."
        )
    if img_w_px <= 0 or img_h_px <= 0:
        raise ValueError(f"Invalid image dimensions {img_w_px}x{img_h_px} in '{image_path.name}'.")
    if img_mode != "RGB":
        raise ValueError(
            f"Unsupported color mode {img_mode!r} in '{image_path.name}'. "
            f"Every input image must be a 3-channel RGB photograph."
        )
    if not raw_img_icc:
        raise ValueError(
            f"Input JPEG '{image_path.name}' does not contain an embedded ICC profile. "
            f"Untagged photography will not be silently assumed to be sRGB."
        )

    img_icc = inspect_icc_profile(bytes(raw_img_icc), f"{image_path.stem}_embedded_icc")
    if img_icc.num_components != 3 or img_icc.color_space_sig != "RGB ":
        raise ValueError(
            f"Input JPEG '{image_path.name}' has pixel mode 'RGB', but its embedded ICC profile "
            f"'{img_icc.description}' is {img_icc.color_space_sig.strip()!r} (/N={img_icc.num_components}) "
            f"instead of 3-channel 'RGB '."
        )

    return ValidatedInputImage(
        path=image_path,
        source_format="JPEG",
        encoded_stream_bytes=raw_jpeg_bytes,
        pdf_filter=pikepdf.Name.DCTDecode,
        width_px=img_w_px,
        height_px=img_h_px,
        bits_per_component=8,
        icc_info=img_icc,
        audit_payload_sha256=hashlib.sha256(raw_jpeg_bytes).digest(),
        audit_decoded_byte_len=None,
    )


def _extract_tiff_icc_bytes(page: tifffile.TiffPage, image_name: str) -> bytes:
    """Extract raw ICC profile bytes from TIFF tag 34675 (InterColorProfile)."""
    icc_tag = page.tags.get(34675)
    if icc_tag is None or icc_tag.value is None:
        raise ValueError(
            f"Input TIFF '{image_name}' does not contain an embedded ICC profile "
            f"(missing TIFF tag 34675 / InterColorProfile). Untagged photography will not be "
            f"silently assumed to be sRGB."
        )

    val = icc_tag.value
    if isinstance(val, bytes):
        raw_icc = val
    elif isinstance(val, bytearray):
        raw_icc = bytes(val)
    elif isinstance(val, np.ndarray):
        raw_icc = val.astype(np.uint8, copy=False).tobytes()
    elif isinstance(val, (list, tuple)):
        raw_icc = bytes(int(b) & 0xFF for b in val)
    else:
        raise ValueError(
            f"Input TIFF '{image_name}' has unexpected TIFF tag 34675 payload type {type(val).__name__}."
        )

    if not raw_icc:
        raise ValueError(
            f"Input TIFF '{image_name}' has an empty TIFF tag 34675 (InterColorProfile)."
        )
    return raw_icc


def _validate_tiff_image(image_path: Path) -> ValidatedInputImage:
    """Validate an 8-bit or 16-bit 3-channel RGB TIFF and pack lossless /FlateDecode stream."""
    try:
        with tifffile.TiffFile(image_path) as tf:
            if not tf.pages:
                raise ValueError(f"TIFF file '{image_path.name}' contains no image pages.")
            page = tf.pages[0]

            photometric = int(page.photometric)
            if photometric != 2:
                photometric_label = _TIFF_PHOTOMETRIC_LABELS.get(photometric, f"code {photometric}")
                raise ValueError(
                    f"Unsupported TIFF photometric color mode '{photometric_label}' in '{image_path.name}'. "
                    f"Expected 3-channel RGB (PhotometricInterpretation=2)."
                )

            samples_per_pixel = int(page.samplesperpixel)
            if samples_per_pixel != 3:
                extra_hint = " (RGBA / ExtraSamples detected)" if samples_per_pixel == 4 else ""
                raise ValueError(
                    f"Unsupported channel count ({samples_per_pixel} samples/pixel{extra_hint}) in "
                    f"'{image_path.name}'. Expected 3-channel RGB without alpha."
                )

            raw_bps = page.bitspersample
            if isinstance(raw_bps, tuple):
                if len(set(raw_bps)) != 1:
                    raise ValueError(
                        f"Mixed BitsPerSample {raw_bps} in '{image_path.name}' is unsupported."
                    )
                bits_per_sample = int(raw_bps[0])
            else:
                bits_per_sample = int(raw_bps)

            if bits_per_sample not in (8, 16):
                raise ValueError(
                    f"Unsupported bit depth ({bits_per_sample}-bit) in '{image_path.name}'. "
                    f"Only 8-bit and 16-bit RGB TIFF images are supported."
                )

            raw_sfmt = page.sampleformat
            sample_fmt = int(raw_sfmt[0]) if isinstance(raw_sfmt, tuple) else int(raw_sfmt)
            if sample_fmt != 1:
                raise ValueError(
                    f"Unsupported TIFF SampleFormat={sample_fmt} in '{image_path.name}' "
                    f"(expected unsigned integer RGB samples)."
                )

            raw_icc_bytes = _extract_tiff_icc_bytes(page, image_path.name)
            img_icc = inspect_icc_profile(raw_icc_bytes, f"{image_path.stem}_embedded_icc")
            if img_icc.num_components != 3 or img_icc.color_space_sig != "RGB ":
                raise ValueError(
                    f"Input TIFF '{image_path.name}' has RGB pixels, but its embedded ICC profile "
                    f"'{img_icc.description}' is {img_icc.color_space_sig.strip()!r} "
                    f"(/N={img_icc.num_components}) instead of 3-channel 'RGB '."
                )

            planar_config = int(page.planarconfig) if page.planarconfig is not None else 1
            pixels = page.asarray()
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Could not decode TIFF file '{image_path.name}': {exc}") from exc

    if planar_config == 2 and pixels.ndim == 3 and pixels.shape[0] == 3:
        pixels = np.moveaxis(pixels, 0, -1)

    if pixels.ndim != 3 or pixels.shape[2] != 3:
        raise ValueError(
            f"Unexpected decoded pixel array shape {pixels.shape} in '{image_path.name}' "
            f"(expected H x W x 3)."
        )

    height_px = int(pixels.shape[0])
    width_px = int(pixels.shape[1])
    if width_px <= 0 or height_px <= 0:
        raise ValueError(f"Invalid TIFF dimensions {width_px}x{height_px} in '{image_path.name}'.")

    if bits_per_sample == 8:
        if pixels.dtype != np.uint8:
            raise ValueError(
                f"Expected uint8 pixel array for 8-bit TIFF '{image_path.name}', got {pixels.dtype}."
            )
        raw_interleaved_bytes = np.ascontiguousarray(pixels, dtype=np.uint8).tobytes()
    else:
        if pixels.dtype.kind != "u" or pixels.dtype.itemsize != 2:
            raise ValueError(
                f"Expected uint16 pixel array for 16-bit TIFF '{image_path.name}', got {pixels.dtype}."
            )
        # PDF 1.6 requires 16-bit image samples in big-endian (>u2) interleaved RGB order
        raw_interleaved_bytes = np.ascontiguousarray(pixels, dtype=">u2").tobytes()

    expected_len = width_px * height_px * 3 * (bits_per_sample // 8)
    if len(raw_interleaved_bytes) != expected_len:
        raise RuntimeError(
            f"Internal byte length mismatch for '{image_path.name}': "
            f"got {len(raw_interleaved_bytes)}, expected {expected_len}."
        )

    decoded_sha256 = hashlib.sha256(raw_interleaved_bytes).digest()
    flate_bytes = zlib.compress(raw_interleaved_bytes, level=6)

    return ValidatedInputImage(
        path=image_path,
        source_format="TIFF",
        encoded_stream_bytes=flate_bytes,
        pdf_filter=pikepdf.Name.FlateDecode,
        width_px=width_px,
        height_px=height_px,
        bits_per_component=bits_per_sample,
        icc_info=img_icc,
        audit_payload_sha256=decoded_sha256,
        audit_decoded_byte_len=expected_len,
    )


def load_and_validate_image(image_path: Path) -> ValidatedInputImage:
    """Validate an input JPEG or 8/16-bit RGB TIFF image without resampling or color conversion."""
    if not image_path.is_file():
        raise FileNotFoundError(f"Input image file does not exist on disk: {image_path}")

    ext = image_path.suffix.lower()
    if ext in JPEG_EXTENSIONS:
        return _validate_jpeg_image(image_path)
    if ext in TIFF_EXTENSIONS:
        return _validate_tiff_image(image_path)
    raise ValueError(
        f"Unsupported image file extension '{image_path.suffix}' for '{image_path.name}'. "
        f"Supported extensions: .jpg, .jpeg, .tif, .tiff."
    )


def _validate_srgb_tuple(name: str, rgb: tuple[int, int, int]) -> None:
    if len(rgb) != 3 or not all(isinstance(c, int) and 0 <= c <= 255 for c in rgb):
        raise ValueError(f"{name} must be a 3-tuple of 8-bit integers in 0..255; got {rgb!r}.")


def validate_environment_and_profiles(
    output_profile_path: Path,
    location: str,
    calendar_year: int,
    layout_spec: CalendarLayoutSpec | None = None,
) -> tuple[ICCProfileInfo, ICCProfileInfo]:
    """Validate system font, sRGB profile, 3-channel RGB printer profile, and layout geometry."""
    resolved_layout = (
        resolve_calendar_layout(DEFAULT_LAYOUT_NAME) if layout_spec is None else layout_spec
    )
    page_w_mm = resolved_layout.page_width_mm
    page_h_mm = resolved_layout.page_height_mm

    if not FONT_PATH.is_file():
        raise FileNotFoundError(f"Required TrueType font FONT_PATH does not exist: {FONT_PATH}")
    if not SRGB_PROFILE_PATH.is_file():
        raise FileNotFoundError(f"Required sRGB ICC profile does not exist: {SRGB_PROFILE_PATH}")
    if not output_profile_path.is_file():
        raise FileNotFoundError(
            f"Selected Printer Colour Profile does not exist on disk: {output_profile_path}"
        )

    if location not in MONTH_NAMES or len(MONTH_NAMES[location]) != 12:
        raise ValueError(f"Invalid Country / Region configuration: {location!r}.")
    if not isinstance(calendar_year, int) or not (1583 <= calendar_year <= 9999):
        raise ValueError(f"Invalid Gregorian calendar year: {calendar_year!r}.")

    if resolved_layout.nominal_width_mm <= 0 or resolved_layout.nominal_height_mm <= 0:
        raise ValueError(
            f"Layout dimensions must be positive; got "
            f"{resolved_layout.nominal_width_mm} x {resolved_layout.nominal_height_mm} mm."
        )
    if page_w_mm <= 0 or page_h_mm <= 0:
        raise ValueError(
            f"MediaBox dimensions must be positive; got {page_w_mm} x {page_h_mm} mm."
        )
    if TRIM_INSET_MM < 0 or (2.0 * TRIM_INSET_MM) >= min(page_w_mm, page_h_mm):
        raise ValueError(
            f"TRIM_INSET_MM={TRIM_INSET_MM} mm is invalid for MediaBox "
            f"{page_w_mm} x {page_h_mm} mm."
        )
    if (
        resolved_layout.nominal_rectangle_height_mm <= 0
        or resolved_layout.rectangle_height_mm <= 0
        or resolved_layout.rectangle_height_mm > page_h_mm
    ):
        raise ValueError(
            f"rectangle_height_mm={resolved_layout.rectangle_height_mm} mm must be within "
            f"(0, {page_h_mm}]."
        )
    if HORIZONTAL_MARGIN_MM < 0 or (2.0 * HORIZONTAL_MARGIN_MM) >= page_w_mm:
        raise ValueError(
            f"HORIZONTAL_MARGIN_MM={HORIZONTAL_MARGIN_MM} mm leaves no usable width inside "
            f"page_width_mm={page_w_mm} mm."
        )
    if resolved_layout.text_target_height_mm <= 0:
        raise ValueError(
            f"text_target_height_mm must be positive; got {resolved_layout.text_target_height_mm}."
        )
    if resolved_layout.month_to_days_gap_mm < 0 or resolved_layout.inter_day_gap_mm < 0:
        raise ValueError(
            f"Layout horizontal gaps must be non-negative; got "
            f"month_to_days_gap_mm={resolved_layout.month_to_days_gap_mm}, "
            f"inter_day_gap_mm={resolved_layout.inter_day_gap_mm}."
        )
    if TEXT_HEIGHT_MODE not in {"cap_height", "em_size"}:
        raise ValueError(
            f"TEXT_HEIGHT_MODE must be 'cap_height' or 'em_size'; got {TEXT_HEIGHT_MODE!r}."
        )
    if not (0.0 <= RECTANGLE_OPACITY <= 1.0):
        raise ValueError(f"RECTANGLE_OPACITY must be in [0.0, 1.0]; got {RECTANGLE_OPACITY}.")

    _validate_srgb_tuple("RECTANGLE_SRGB", RECTANGLE_SRGB)
    _validate_srgb_tuple("NORMAL_TEXT_SRGB", NORMAL_TEXT_SRGB)
    _validate_srgb_tuple("HOLIDAY_TEXT_SRGB", HOLIDAY_TEXT_SRGB)

    srgb_icc = inspect_icc_profile(SRGB_PROFILE_PATH.read_bytes(), SRGB_PROFILE_PATH.stem)
    if srgb_icc.num_components != 3 or srgb_icc.color_space_sig != "RGB ":
        raise ValueError(
            f"SRGB_PROFILE_PATH must be a 3-channel RGB ICC profile; found /N={srgb_icc.num_components}."
        )
    output_icc = inspect_icc_profile(output_profile_path.read_bytes(), output_profile_path.stem)
    if output_icc.num_components != 3 or output_icc.color_space_sig != "RGB ":
        raise ValueError(
            f"Printer Colour Profile '{output_icc.description}' must be a 3-channel RGB ICC profile "
            f"for 24-bit RGB rasterization and Windows GDI printing "
            f"(found {output_icc.color_space_sig.strip()!r}, /N={output_icc.num_components})."
        )
    return srgb_icc, output_icc


# ==============================================================================
# Font Registration, Month (01..12) & Cover (13) Layout, & Width Validation
# ==============================================================================

def register_font_and_compute_sizing(
    text_target_height_mm: float | None = None,
) -> FontSizing:
    """Register FONT_PATH as a subsetted ReportLab TTFont and resolve point sizing."""
    resolved_target_mm = (
        resolve_calendar_layout(DEFAULT_LAYOUT_NAME).text_target_height_mm
        if text_target_height_mm is None
        else text_target_height_mm
    )
    if FONT_INTERNAL_NAME not in pdfmetrics.getRegisteredFontNames():
        tt_font = TTFont(FONT_INTERNAL_NAME, str(FONT_PATH))
        pdfmetrics.registerFont(tt_font)
    else:
        tt_font = pdfmetrics.getFont(FONT_INTERNAL_NAME)

    raw_cap_height = getattr(tt_font.face, "capHeight", 0)
    if raw_cap_height and raw_cap_height > 0:
        cap_height_per_1000 = float(raw_cap_height)
    else:
        raw_ascent = getattr(tt_font.face, "ascent", 0)
        if not raw_ascent or raw_ascent <= 0:
            raise ValueError(
                f"TrueType font '{FONT_PATH}' exposes neither valid capHeight nor ascent metrics."
            )
        LOGGER.warning(
            "Font '%s' lacks a positive capHeight metric; falling back to ascent (%.3f / 1000 em).",
            FONT_PATH.name,
            float(raw_ascent),
        )
        cap_height_per_1000 = float(raw_ascent)

    target_pt = resolved_target_mm * PT_PER_MM
    if TEXT_HEIGHT_MODE == "cap_height":
        font_size_pt = target_pt * (1000.0 / cap_height_per_1000)
        cap_height_pt = target_pt
    elif TEXT_HEIGHT_MODE == "em_size":
        font_size_pt = target_pt
        cap_height_pt = font_size_pt * (cap_height_per_1000 / 1000.0)
    else:
        raise ValueError(f"Unsupported TEXT_HEIGHT_MODE={TEXT_HEIGHT_MODE!r}.")

    return FontSizing(
        font_name=FONT_INTERNAL_NAME,
        font_size_pt=font_size_pt,
        cap_height_pt=cap_height_pt,
    )


def build_month_layout(
    year: int,
    month: int,
    *,
    font_name: str = FONT_INTERNAL_NAME,
    font_size_pt: float | None = None,
    location: str = DEFAULT_CALENDAR_LOCATION,
    layout_spec: CalendarLayoutSpec | None = None,
) -> SheetLayout:
    """Construct an ordered list of exact-coordinate tokens for months 1..12 without space chars."""
    if not (1 <= month <= 12):
        raise ValueError(f"Month must be in 1..12; got {month!r}.")

    resolved_layout = (
        resolve_calendar_layout(DEFAULT_LAYOUT_NAME) if layout_spec is None else layout_spec
    )
    resolved_font_size_pt = (
        register_font_and_compute_sizing(resolved_layout.text_target_height_mm).font_size_pt
        if font_size_pt is None
        else font_size_pt
    )

    month_name = MONTH_NAMES[location][month - 1]
    if " " in month_name:
        raise ValueError(f"Month token {month_name!r} must not contain ASCII space characters.")

    days_in_month = calendar.monthrange(year, month)[1]
    month_gap_pt = resolved_layout.month_to_days_gap_mm * PT_PER_MM
    inter_day_gap_pt = resolved_layout.inter_day_gap_mm * PT_PER_MM

    tokens: list[LayoutToken] = []
    month_width_pt = float(pdfmetrics.stringWidth(month_name, font_name, resolved_font_size_pt))
    tokens.append(
        LayoutToken(
            text=month_name,
            srgb=NORMAL_TEXT_SRGB,
            width_pt=month_width_pt,
            gap_after_pt=month_gap_pt,
        )
    )

    for day in range(1, days_in_month + 1):
        day_date = datetime.date(year, month, day)
        holiday = is_sunday_or_bankholiday(day_date)
        day_text = str(day)
        day_width_pt = float(pdfmetrics.stringWidth(day_text, font_name, resolved_font_size_pt))
        gap_pt = inter_day_gap_pt if day < days_in_month else 0.0
        tokens.append(
            LayoutToken(
                text=day_text,
                srgb=HOLIDAY_TEXT_SRGB if holiday else NORMAL_TEXT_SRGB,
                width_pt=day_width_pt,
                gap_after_pt=gap_pt,
            )
        )

    total_width_pt = sum(tok.width_pt + tok.gap_after_pt for tok in tokens)
    return SheetLayout(
        year=year,
        slot=month,
        display_label=month_name,
        tokens=tuple(tokens),
        total_width_pt=total_width_pt,
    )


def build_cover_layout(
    year: int,
    *,
    font_name: str = FONT_INTERNAL_NAME,
    font_size_pt: float | None = None,
    layout_spec: CalendarLayoutSpec | None = None,
) -> SheetLayout:
    """Construct the Cover Sheet (slot 13) layout containing only the centered 4-digit year."""
    resolved_layout = (
        resolve_calendar_layout(DEFAULT_LAYOUT_NAME) if layout_spec is None else layout_spec
    )
    resolved_font_size_pt = (
        register_font_and_compute_sizing(resolved_layout.text_target_height_mm).font_size_pt
        if font_size_pt is None
        else font_size_pt
    )
    year_text = str(year)
    if " " in year_text:
        raise ValueError(f"Cover year token {year_text!r} must not contain spaces.")

    year_width_pt = float(pdfmetrics.stringWidth(year_text, font_name, resolved_font_size_pt))
    token = LayoutToken(
        text=year_text,
        srgb=NORMAL_TEXT_SRGB,
        width_pt=year_width_pt,
        gap_after_pt=0.0,
    )
    return SheetLayout(
        year=year,
        slot=13,
        display_label=f"Cover {year_text}",
        tokens=(token,),
        total_width_pt=year_width_pt,
    )


def build_and_validate_sheet_layout(
    *,
    year: int,
    slot: int,
    location: str,
    font_sizing: FontSizing,
    usable_width_pt: float,
    layout_spec: CalendarLayoutSpec | None = None,
) -> SheetLayout:
    """Build layout for slot 1..13 and enforce strict width validation (no auto-shrinking)."""
    resolved_layout = (
        resolve_calendar_layout(DEFAULT_LAYOUT_NAME) if layout_spec is None else layout_spec
    )
    if slot == 13:
        layout = build_cover_layout(
            year,
            font_name=font_sizing.font_name,
            font_size_pt=font_sizing.font_size_pt,
            layout_spec=resolved_layout,
        )
    elif 1 <= slot <= 12:
        layout = build_month_layout(
            year,
            slot,
            font_name=font_sizing.font_name,
            font_size_pt=font_sizing.font_size_pt,
            location=location,
            layout_spec=resolved_layout,
        )
    else:
        raise ValueError(f"Slot must be in 1..13; got {slot!r}.")

    if layout.total_width_pt > usable_width_pt:
        usable_width_mm = usable_width_pt * MM_PER_PT
        overflow_mm = (layout.total_width_pt - usable_width_pt) * MM_PER_PT
        raise ValueError(
            f"Calendar line overflow for {layout.display_label} ({year}) in layout "
            f"{resolved_layout.name!r}: measured row width is {layout.total_width_mm:.2f} mm, "
            f"exceeding usable_width_mm limit of {usable_width_mm:.2f} mm by {overflow_mm:.2f} mm "
            f"(auto-shrinking is disabled). Adjust one or more of: "
            f"text_target_height_mm ({resolved_layout.text_target_height_mm}), "
            f"month_to_days_gap_mm ({resolved_layout.month_to_days_gap_mm}), "
            f"inter_day_gap_mm ({resolved_layout.inter_day_gap_mm}), or "
            f"HORIZONTAL_MARGIN_MM ({HORIZONTAL_MARGIN_MM})."
        )

    return layout


# ==============================================================================
# Base Vector & Typography Construction via ReportLab (In-Memory)
# ==============================================================================

def build_reportlab_overlay_pdf(
    page_w_pt: float,
    page_h_pt: float,
    rect_h_pt: float,
    font_sizing: FontSizing,
    layout: SheetLayout,
    *,
    bottom_bleed_pt: float = EDGE_BLEED_MM * PT_PER_MM,
) -> bytes:
    """Build in-memory PDF with subsetted TrueType typography and bottom overlay bar."""
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=(page_w_pt, page_h_pt), pageCompression=0)

    # Layer 2: Semi-transparent bottom bar isolated via saveState/restoreState (q ... Q)
    c.saveState()
    c.setFillColorRGB(*(channel / 255.0 for channel in RECTANGLE_SRGB))
    c.setFillAlpha(RECTANGLE_OPACITY)
    c.rect(0.0, 0.0, page_w_pt, rect_h_pt, stroke=0, fill=1)
    c.restoreState()

    # Layer 3: Opaque exact-coordinate token typography (no space characters)
    c.saveState()
    c.setFillAlpha(1.0)
    c.setFont(font_sizing.font_name, font_sizing.font_size_pt)

    x_cursor_pt = (page_w_pt - layout.total_width_pt) / 2.0
    visible_rect_h_pt = rect_h_pt - bottom_bleed_pt
    y_baseline_pt = bottom_bleed_pt + (visible_rect_h_pt - font_sizing.cap_height_pt) / 2.0

    for token in layout.tokens:
        # Force explicit rg emission even for (0, 0, 0) so ReportLab never falls back to default DeviceGray
        r_f, g_f, b_f = (channel / 255.0 for channel in token.srgb)
        c._code.append(f"{r_f:.8f} {g_f:.8f} {b_f:.8f} rg")
        c.drawString(x_cursor_pt, y_baseline_pt, token.text)
        x_cursor_pt += token.width_pt + token.gap_after_pt

    c.restoreState()
    c.showPage()
    c.save()
    return buffer.getvalue()


# ==============================================================================
# Strict ICC Color Management & PDF/X-4 Finalization (pikepdf)
# ==============================================================================

IMAGE_RENDERING_INTENT_MAP: dict[str, pikepdf.Name] = {
    "Relative": pikepdf.Name.RelativeColorimetric,
    "Perceptual": pikepdf.Name.Perceptual,
}


def resolve_image_rendering_intent(intent_option: str) -> pikepdf.Name:
    """Map a GUI image rendering intent option ('Relative' or 'Perceptual') to a PDF Name."""
    normalized = intent_option.strip()
    if normalized in IMAGE_RENDERING_INTENT_MAP:
        return IMAGE_RENDERING_INTENT_MAP[normalized]
    raise ValueError(
        f"Unsupported Rendering Intent (images) {intent_option!r} "
        f"(expected one of {IMAGE_RENDERING_INTENT_OPTIONS})."
    )


def _dec(value: float) -> Decimal:
    """Convert float to clean fixed-precision Decimal for PDF dictionaries and operators."""
    return Decimal(f"{value:.6f}")


def _make_icc_stream(pdf: pikepdf.Pdf, icc_info: ICCProfileInfo) -> pikepdf.Stream:
    """Embed an ICC profile stream with header-derived /N and /Alternate."""
    stream = pikepdf.Stream(pdf, icc_info.raw_bytes)
    stream[pikepdf.Name.N] = icc_info.num_components
    stream[pikepdf.Name.Alternate] = icc_info.alternate_space
    return stream


def _font_has_embedded_stream(font_obj: pikepdf.Object) -> bool:
    """Return True if a PDF Font dictionary embeds FontFile, FontFile2, or FontFile3."""
    embedded_keys = ("/FontFile", "/FontFile2", "/FontFile3")

    if "/FontDescriptor" in font_obj:
        descriptor = font_obj["/FontDescriptor"]
        if any(k in descriptor for k in embedded_keys):
            return True

    if "/DescendantFonts" in font_obj:
        for descendant in font_obj["/DescendantFonts"]:
            if "/FontDescriptor" in descendant:
                descriptor = descendant["/FontDescriptor"]
                if any(k in descriptor for k in embedded_keys):
                    return True

    return False


_CMAP_MAX_ENTRIES_PER_BLOCK = 100
_CMAP_BLOCK_HEADER_RE = re.compile(
    r"^(\s*)(\d+)\s+(beginbfchar|beginbfrange|begincodespacerange)\s*$"
)


def _normalize_tounicode_cmap_bytes(
    raw_cmap: bytes,
    max_entries_per_block: int = _CMAP_MAX_ENTRIES_PER_BLOCK,
) -> bytes:
    """Split ToUnicode CMap blocks (>100 entries) into ISO 32000-1 / Adobe #5411 compliant <=100 chunks.

    ReportLab's TrueType subsetter writes all 128 subset slots into a single '128 beginbfchar'
    section, violating the PDF/Adobe CMap limit of 100 entries per beginbfchar/beginbfrange block
    and triggering Ghostscript's 'A CMap has too many code maps.' warning.
    """
    text = raw_cmap.decode("latin-1")
    lines = text.splitlines()
    out_lines: list[str] = []
    idx = 0
    changed = False

    while idx < len(lines):
        match = _CMAP_BLOCK_HEADER_RE.match(lines[idx])
        if match is None:
            out_lines.append(lines[idx])
            idx += 1
            continue

        indent, declared_count_str, begin_kw = match.groups()
        end_kw = begin_kw.replace("begin", "end", 1)
        idx += 1
        entries: list[str] = []
        found_end = False

        while idx < len(lines):
            stripped = lines[idx].strip()
            if stripped == end_kw:
                found_end = True
                idx += 1
                break
            if stripped:
                entries.append(lines[idx])
            idx += 1

        if not found_end:
            raise ValueError(
                f"Malformed /ToUnicode CMap stream: '{begin_kw}' without matching '{end_kw}'."
            )

        if len(entries) <= max_entries_per_block and int(declared_count_str) == len(entries):
            out_lines.append(f"{indent}{len(entries)} {begin_kw}")
            out_lines.extend(entries)
            out_lines.append(f"{indent}{end_kw}")
        else:
            changed = True
            for start in range(0, len(entries), max_entries_per_block):
                chunk = entries[start : start + max_entries_per_block]
                out_lines.append(f"{indent}{len(chunk)} {begin_kw}")
                out_lines.extend(chunk)
                out_lines.append(f"{indent}{end_kw}")

    if not changed:
        return raw_cmap

    trailing_newline = "\n" if text.endswith(("\n", "\r")) else ""
    return ("\n".join(out_lines) + trailing_newline).encode("latin-1")


def _assert_valid_tounicode_cmap(raw_cmap: bytes, font_label: str) -> None:
    """Assert that every beginbfchar/beginbfrange/begincodespacerange block has <= 100 entries."""
    lines = raw_cmap.decode("latin-1").splitlines()
    idx = 0
    while idx < len(lines):
        match = _CMAP_BLOCK_HEADER_RE.match(lines[idx])
        if match is None:
            idx += 1
            continue

        _, declared_count_str, begin_kw = match.groups()
        declared_count = int(declared_count_str)
        assert declared_count <= _CMAP_MAX_ENTRIES_PER_BLOCK, (
            f"Font {font_label} /ToUnicode CMap '{begin_kw}' declares {declared_count} entries "
            f"(PDF specification allows at most {_CMAP_MAX_ENTRIES_PER_BLOCK})."
        )
        end_kw = begin_kw.replace("begin", "end", 1)
        idx += 1
        actual_count = 0
        found_end = False
        while idx < len(lines):
            stripped = lines[idx].strip()
            if stripped == end_kw:
                found_end = True
                idx += 1
                break
            if stripped:
                actual_count += 1
            idx += 1
        assert found_end, f"Font {font_label} /ToUnicode CMap '{begin_kw}' missing '{end_kw}'."
        assert actual_count == declared_count, (
            f"Font {font_label} /ToUnicode CMap '{begin_kw}' declares {declared_count} entries, "
            f"but contains {actual_count}."
        )


def _normalize_font_tounicode_cmaps(pdf: pikepdf.Pdf, resources: pikepdf.Dictionary) -> None:
    """Normalize /ToUnicode CMap streams on all fonts in Resources to <= 100 entries per block."""
    if "/Font" in resources:
        fonts_dict = resources["/Font"]
        for font_key in list(fonts_dict.keys()):
            font_obj = fonts_dict[font_key]
            if "/ToUnicode" in font_obj:
                raw_cmap = font_obj["/ToUnicode"].read_bytes()
                fixed_cmap = _normalize_tounicode_cmap_bytes(raw_cmap)
                if fixed_cmap != raw_cmap:
                    font_obj[pikepdf.Name.ToUnicode] = pdf.make_stream(fixed_cmap)

    if "/XObject" in resources:
        for xobj_key in list(resources["/XObject"].keys()):
            xobj = resources["/XObject"][xobj_key]
            if xobj.get("/Subtype") == pikepdf.Name.Form and "/Resources" in xobj:
                _normalize_font_tounicode_cmaps(pdf, xobj["/Resources"])


def _clean_unembedded_fonts_in_resources(resources: pikepdf.Dictionary) -> set[str]:
    """Remove unused unembedded fonts (e.g. ReportLab /F1 Helvetica) from Resources."""
    removed: set[str] = set()
    if "/Font" in resources:
        fonts_dict = resources["/Font"]
        for font_key in list(fonts_dict.keys()):
            if not _font_has_embedded_stream(fonts_dict[font_key]):
                del fonts_dict[font_key]
                removed.add(str(font_key))

    if "/XObject" in resources:
        for xobj_key in list(resources["/XObject"].keys()):
            xobj = resources["/XObject"][xobj_key]
            if xobj.get("/Subtype") == pikepdf.Name.Form and "/Resources" in xobj:
                _clean_unembedded_fonts_in_resources(xobj["/Resources"])

    return removed


def _rewrite_overlay_instructions(
    raw_instructions: list[pikepdf.ContentStreamInstruction],
    removed_fonts: set[str],
) -> list[pikepdf.ContentStreamInstruction]:
    """Eliminate unused unembedded font calls and rewrite all device colors to /CS_sRGB."""
    op_ri = pikepdf.Operator("ri")
    op_cs_fill = pikepdf.Operator("cs")
    op_cs_stroke = pikepdf.Operator("CS")
    op_sc_fill = pikepdf.Operator("sc")
    op_sc_stroke = pikepdf.Operator("SC")
    op_tf = pikepdf.Operator("Tf")
    op_bt = pikepdf.Operator("BT")
    op_et = pikepdf.Operator("ET")

    text_showing_ops = {
        pikepdf.Operator("Tj"),
        pikepdf.Operator("TJ"),
        pikepdf.Operator("'"),
        pikepdf.Operator('"'),
    }

    # Pass 1: Strip Tf references to removed unembedded fonts (verify they never show glyphs)
    cleaned_pass1: list[pikepdf.ContentStreamInstruction] = []
    active_font: str | None = None
    for instruction in raw_instructions:
        operands, operator = instruction
        if operator == op_tf and len(operands) >= 1:
            font_name = str(operands[0])
            active_font = font_name
            if font_name in removed_fonts:
                continue
        elif operator in text_showing_ops and active_font in removed_fonts:
            raise RuntimeError(
                f"Unembedded font {active_font} was actively used to draw text in content stream."
            )
        cleaned_pass1.append((list(operands), operator))

    # Pass 2: Drop dead ReportLab preamble BT ... ET blocks that contain zero text-showing ops
    cleaned_pass2: list[pikepdf.ContentStreamInstruction] = []
    idx = 0
    while idx < len(cleaned_pass1):
        operands, operator = cleaned_pass1[idx]
        if operator == op_bt:
            block: list[pikepdf.ContentStreamInstruction] = [(operands, operator)]
            has_text_show = False
            has_valid_tf = False
            idx += 1
            while idx < len(cleaned_pass1):
                b_operands, b_operator = cleaned_pass1[idx]
                block.append((b_operands, b_operator))
                if b_operator in text_showing_ops:
                    has_text_show = True
                if b_operator == op_tf:
                    has_valid_tf = True
                idx += 1
                if b_operator == op_et:
                    break
            if has_text_show or has_valid_tf:
                cleaned_pass2.extend(block)
        else:
            cleaned_pass2.append((operands, operator))
            idx += 1

    # Pass 3: Explicitly initialize /CS_sRGB + /RelativeColorimetric and rewrite all device color ops
    rewritten: list[pikepdf.ContentStreamInstruction] = [
        ([pikepdf.Name.RelativeColorimetric], op_ri),
        ([pikepdf.Name.CS_sRGB], op_cs_fill),
        ([Decimal(0), Decimal(0), Decimal(0)], op_sc_fill),
        ([pikepdf.Name.CS_sRGB], op_cs_stroke),
        ([Decimal(0), Decimal(0), Decimal(0)], op_sc_stroke),
    ]

    op_rg_fill = pikepdf.Operator("rg")
    op_rg_stroke = pikepdf.Operator("RG")
    op_g_fill = pikepdf.Operator("g")
    op_g_stroke = pikepdf.Operator("G")
    op_k_fill = pikepdf.Operator("k")
    op_k_stroke = pikepdf.Operator("K")

    for operands, operator in cleaned_pass2:
        if operator == op_rg_fill:
            r, g, b = operands
            rewritten.append(([pikepdf.Name.RelativeColorimetric], op_ri))
            rewritten.append(([pikepdf.Name.CS_sRGB], op_cs_fill))
            rewritten.append(([r, g, b], op_sc_fill))
        elif operator == op_rg_stroke:
            r, g, b = operands
            rewritten.append(([pikepdf.Name.RelativeColorimetric], op_ri))
            rewritten.append(([pikepdf.Name.CS_sRGB], op_cs_stroke))
            rewritten.append(([r, g, b], op_sc_stroke))
        elif operator == op_g_fill:
            (gray,) = operands
            rewritten.append(([pikepdf.Name.RelativeColorimetric], op_ri))
            rewritten.append(([pikepdf.Name.CS_sRGB], op_cs_fill))
            rewritten.append(([gray, gray, gray], op_sc_fill))
        elif operator == op_g_stroke:
            (gray,) = operands
            rewritten.append(([pikepdf.Name.RelativeColorimetric], op_ri))
            rewritten.append(([pikepdf.Name.CS_sRGB], op_cs_stroke))
            rewritten.append(([gray, gray, gray], op_sc_stroke))
        elif operator in (op_k_fill, op_k_stroke):
            raise RuntimeError(f"Unexpected DeviceCMYK operator {operator} in ReportLab overlay stream.")
        else:
            rewritten.append((operands, operator))

    return rewritten


def _format_timestamps(now: datetime.datetime) -> tuple[str, str]:
    """Return synchronized (PDF D:... timestamp, XMP ISO-8601 timestamp) strings."""
    utc_offset = now.utcoffset() or datetime.timedelta(0)
    total_seconds = int(utc_offset.total_seconds())
    sign = "+" if total_seconds >= 0 else "-"
    abs_minutes = abs(total_seconds) // 60
    off_hh, off_mm = divmod(abs_minutes, 60)

    base_pdf = now.strftime("%Y%m%d%H%M%S")
    pdf_date = f"D:{base_pdf}{sign}{off_hh:02d}'{off_mm:02d}'"

    base_xmp = now.strftime("%Y-%m-%dT%H:%M:%S")
    xmp_date = f"{base_xmp}{sign}{off_hh:02d}:{off_mm:02d}"
    return pdf_date, xmp_date


def _build_pdfx4_xmp_packet(
    *,
    title: str,
    creator: str,
    producer: str,
    xmp_timestamp: str,
    doc_uuid: str,
    instance_uuid: str,
) -> bytes:
    """Build an uncompressed UTF-8 XMP metadata packet compliant with ISO 15930-7 (PDF/X-4)."""
    esc_title = xml_escape(title)
    esc_creator = xml_escape(creator)
    esc_producer = xml_escape(producer)
    esc_ts = xml_escape(xmp_timestamp)

    padding = (" " * 80 + "\n") * 8
    xml = (
        f'<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>\n'
        f'<x:xmpmeta xmlns:x="adobe:ns:meta/">\n'
        f'  <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">\n'
        f'    <rdf:Description rdf:about=""\n'
        f'        xmlns:dc="http://purl.org/dc/elements/1.1/"\n'
        f'        xmlns:xmp="http://ns.adobe.com/xap/1.0/"\n'
        f'        xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/"\n'
        f'        xmlns:pdf="http://ns.adobe.com/pdf/1.3/"\n'
        f'        xmlns:pdfxid="http://www.npes.org/pdfx/ns/id/">\n'
        f"      <dc:title>\n"
        f"        <rdf:Alt>\n"
        f'          <rdf:li xml:lang="x-default">{esc_title}</rdf:li>\n'
        f"        </rdf:Alt>\n"
        f"      </dc:title>\n"
        f"      <xmp:CreatorTool>{esc_creator}</xmp:CreatorTool>\n"
        f"      <xmp:CreateDate>{esc_ts}</xmp:CreateDate>\n"
        f"      <xmp:ModifyDate>{esc_ts}</xmp:ModifyDate>\n"
        f"      <xmp:MetadataDate>{esc_ts}</xmp:MetadataDate>\n"
        f"      <xmpMM:DocumentID>uuid:{doc_uuid}</xmpMM:DocumentID>\n"
        f"      <xmpMM:InstanceID>uuid:{instance_uuid}</xmpMM:InstanceID>\n"
        f"      <xmpMM:RenditionClass>default</xmpMM:RenditionClass>\n"
        f"      <pdf:Producer>{esc_producer}</pdf:Producer>\n"
        f"      <pdf:Trapped>False</pdf:Trapped>\n"
        f"      <pdfxid:GTS_PDFXVersion>PDF/X-4</pdfxid:GTS_PDFXVersion>\n"
        f"    </rdf:Description>\n"
        f"  </rdf:RDF>\n"
        f"</x:xmpmeta>\n"
        f"{padding}"
        f'<?xpacket end="w"?>'
    )
    return xml.encode("utf-8")


def assemble_pdfx4_document(
    *,
    overlay_pdf_bytes: bytes,
    input_image: ValidatedInputImage,
    srgb_icc: ICCProfileInfo,
    output_icc: ICCProfileInfo,
    page_w_pt: float,
    page_h_pt: float,
    trim_inset_pt: float,
    document_title: str,
    seed_tag: str,
    image_rendering_intent: pikepdf.Name = pikepdf.Name.RelativeColorimetric,
) -> bytes:
    """Assemble a strictly compliant PDF/X-4:2010 sheet in memory and return its PDF bytes."""
    with pikepdf.open(io.BytesIO(overlay_pdf_bytes)) as pdf:
        if len(pdf.pages) != 1:
            raise RuntimeError(f"Expected single-page overlay PDF; got {len(pdf.pages)} pages.")

        page = pdf.pages[0]

        # 1. Page Boxes: MediaBox and TrimBox, strictly NO ArtBox (ISO 15930-7 Clause 6.2.3)
        media_box = pikepdf.Array([Decimal(0), Decimal(0), _dec(page_w_pt), _dec(page_h_pt)])
        page[pikepdf.Name.MediaBox] = media_box
        if trim_inset_pt == 0.0:
            page[pikepdf.Name.TrimBox] = pikepdf.Array(media_box)
        else:
            page[pikepdf.Name.TrimBox] = pikepdf.Array([
                _dec(trim_inset_pt),
                _dec(trim_inset_pt),
                _dec(page_w_pt - trim_inset_pt),
                _dec(page_h_pt - trim_inset_pt),
            ])

        for forbidden_or_extra_key in (
            "/ArtBox", "/CropBox", "/BleedBox", "/Trans", "/AA", "/PresSteps", "/Annots"
        ):
            if forbidden_or_extra_key in page:
                del page[forbidden_or_extra_key]

        # 2. Embed ICC profile streams dynamically from 128-byte headers
        img_icc_stream = _make_icc_stream(pdf, input_image.icc_info)
        srgb_icc_stream = _make_icc_stream(pdf, srgb_icc)
        output_icc_stream = _make_icc_stream(pdf, output_icc)

        srgb_cs_array = pdf.make_indirect(pikepdf.Array([pikepdf.Name.ICCBased, srgb_icc_stream]))
        img_cs_array = pdf.make_indirect(pikepdf.Array([pikepdf.Name.ICCBased, img_icc_stream]))

        # 3. Lossless Image XObject (/DCTDecode JPEG or /FlateDecode 8/16-bit RGB TIFF)
        img_xobj = pikepdf.Stream(pdf, b"")
        img_xobj.write(input_image.encoded_stream_bytes, filter=input_image.pdf_filter)
        img_xobj[pikepdf.Name.Type] = pikepdf.Name.XObject
        img_xobj[pikepdf.Name.Subtype] = pikepdf.Name.Image
        img_xobj[pikepdf.Name.Width] = input_image.width_px
        img_xobj[pikepdf.Name.Height] = input_image.height_px
        img_xobj[pikepdf.Name.BitsPerComponent] = input_image.bits_per_component
        img_xobj[pikepdf.Name.ColorSpace] = img_cs_array
        img_xobj[pikepdf.Name.Intent] = image_rendering_intent

        # 4. Page Resources: ColorSpace, XObject, ExtGState, and Font Hygiene
        resources = page.get("/Resources", pikepdf.Dictionary())
        page[pikepdf.Name.Resources] = resources

        cs_dict = resources.get("/ColorSpace", pikepdf.Dictionary())
        cs_dict[pikepdf.Name.CS_sRGB] = srgb_cs_array
        resources[pikepdf.Name.ColorSpace] = cs_dict

        xobj_dict = resources.get("/XObject", pikepdf.Dictionary())
        xobj_dict[pikepdf.Name.Im0] = img_xobj
        resources[pikepdf.Name.XObject] = xobj_dict

        ext_gstate = resources.get("/ExtGState", pikepdf.Dictionary())
        for gs_key in list(ext_gstate.keys()):
            gs_obj = ext_gstate[gs_key]
            gs_obj[pikepdf.Name.Type] = pikepdf.Name.ExtGState
            if "/ca" in gs_obj and "/CA" not in gs_obj:
                gs_obj[pikepdf.Name.CA] = gs_obj["/ca"]
            if "/CA" in gs_obj and "/ca" not in gs_obj:
                gs_obj[pikepdf.Name.ca] = gs_obj["/CA"]
            gs_obj[pikepdf.Name.BM] = pikepdf.Name.Normal
            gs_obj[pikepdf.Name.AIS] = False
        resources[pikepdf.Name.ExtGState] = ext_gstate

        removed_fonts = _clean_unembedded_fonts_in_resources(resources)
        if not resources.get("/Font") or len(resources["/Font"]) == 0:
            raise RuntimeError("No embedded fonts remain in Page /Resources /Font after cleanup.")
        _normalize_font_tounicode_cmaps(pdf, resources)

        # 5. Center-cropped ("Cover") Image placement + rewritten /CS_sRGB overlay content stream
        scale = max(page_w_pt / input_image.width_px, page_h_pt / input_image.height_px)
        draw_w = input_image.width_px * scale
        draw_h = input_image.height_px * scale
        x_off = (page_w_pt - draw_w) / 2.0
        y_off = (page_h_pt - draw_h) / 2.0

        image_instructions: list[pikepdf.ContentStreamInstruction] = [
            ([], pikepdf.Operator("q")),
            ([Decimal(0), Decimal(0), _dec(page_w_pt), _dec(page_h_pt)], pikepdf.Operator("re")),
            ([], pikepdf.Operator("W")),
            ([], pikepdf.Operator("n")),
            ([image_rendering_intent], pikepdf.Operator("ri")),
            (
                [_dec(draw_w), Decimal(0), Decimal(0), _dec(draw_h), _dec(x_off), _dec(y_off)],
                pikepdf.Operator("cm"),
            ),
            ([pikepdf.Name.Im0], pikepdf.Operator("Do")),
            ([], pikepdf.Operator("Q")),
        ]

        raw_overlay_ops = list(pikepdf.parse_content_stream(page))
        rewritten_overlay_ops = _rewrite_overlay_instructions(raw_overlay_ops, removed_fonts)

        final_ops: list[pikepdf.ContentStreamInstruction] = (
            image_instructions
            + [([], pikepdf.Operator("q"))]
            + rewritten_overlay_ops
            + [([], pikepdf.Operator("Q"))]
        )
        page[pikepdf.Name.Contents] = pdf.make_stream(pikepdf.unparse_content_stream(final_ops))

        # 6. Page Transparency Blending Group (ISO 15930-7 Clause 6.2.9)
        page[pikepdf.Name.Group] = pikepdf.Dictionary(
            Type=pikepdf.Name.Group,
            S=pikepdf.Name.Transparency,
            CS=srgb_cs_array,
            I=True,
        )

        # 7. OutputIntents on Document /Catalog (ISO 15930-7 Clause 6.2.2)
        output_intent = pdf.make_indirect(
            pikepdf.Dictionary(
                Type=pikepdf.Name.OutputIntent,
                S=pikepdf.Name.GTS_PDFX,
                OutputConditionIdentifier=pikepdf.String(output_icc.description),
                OutputCondition=pikepdf.String(output_icc.description),
                RegistryName=pikepdf.String(""),
                Info=pikepdf.String(output_icc.description),
                DestOutputProfile=output_icc_stream,
            )
        )
        pdf.Root[pikepdf.Name.OutputIntents] = pikepdf.Array([output_intent])

        # 8. Synchronized Document Info & Uncompressed XMP Metadata Packet (ISO 15930-7 Clause 6.7)
        now_local = datetime.datetime.now().astimezone()
        pdf_date, xmp_date = _format_timestamps(now_local)

        seed = f"{input_image.path}|{seed_tag}"
        doc_uuid = str(uuid.uuid5(uuid.NAMESPACE_URL, seed))
        instance_uuid = str(uuid.uuid4())

        for existing_key in list(pdf.docinfo.keys()):
            del pdf.docinfo[existing_key]

        pdf.docinfo[pikepdf.Name.Title] = pikepdf.String(document_title)
        pdf.docinfo[pikepdf.Name.Creator] = pikepdf.String(CREATOR_APPLICATION)
        pdf.docinfo[pikepdf.Name.Producer] = pikepdf.String(PRODUCER_APPLICATION)
        pdf.docinfo[pikepdf.Name.CreationDate] = pikepdf.String(pdf_date)
        pdf.docinfo[pikepdf.Name.ModDate] = pikepdf.String(pdf_date)
        pdf.docinfo[pikepdf.Name.Trapped] = pikepdf.Name("/False")

        xmp_bytes = _build_pdfx4_xmp_packet(
            title=document_title,
            creator=CREATOR_APPLICATION,
            producer=PRODUCER_APPLICATION,
            xmp_timestamp=xmp_date,
            doc_uuid=doc_uuid,
            instance_uuid=instance_uuid,
        )
        metadata_stream = pikepdf.Stream(pdf, b"")
        metadata_stream.write(xmp_bytes)
        metadata_stream[pikepdf.Name.Type] = pikepdf.Name.Metadata
        metadata_stream[pikepdf.Name.Subtype] = pikepdf.Name.XML
        pdf.Root[pikepdf.Name.Metadata] = metadata_stream

        # 9. Deterministic 16-byte two-element trailer /ID & PDF 1.6 save
        id_digest = hashlib.md5(
            (seed + "|" + pdf_date).encode("utf-8") + input_image.audit_payload_sha256
        ).digest()
        inst_digest = hashlib.md5(instance_uuid.encode("utf-8") + id_digest).digest()
        pdf.trailer[pikepdf.Name.ID] = pikepdf.Array([
            pikepdf.String(id_digest),
            pikepdf.String(inst_digest),
        ])

        out_buffer = io.BytesIO()
        pdf.save(
            out_buffer,
            force_version="1.6",
            fix_metadata_version=False,
        )
        return out_buffer.getvalue()


# ==============================================================================
# 6-Point Built-In PDF/X-4 Self-Audit
# ==============================================================================

def self_audit_pdfx4(
    pdf_source: Path | bytes | io.BytesIO,
    expected_image: ValidatedInputImage,
    *,
    expected_image_intent: pikepdf.Name = pikepdf.Name.RelativeColorimetric,
) -> None:
    """Open pdf_source (in-memory bytes/BytesIO or Path) with pikepdf and assert PDF/X-4 compliance."""
    stream_or_path: Path | io.BytesIO = (
        io.BytesIO(pdf_source) if isinstance(pdf_source, bytes) else pdf_source
    )
    with pikepdf.open(stream_or_path) as pdf:
        # 1. PDF version 1.6, unencrypted, and two-element trailer /ID
        assert pdf.pdf_version == "1.6", f"Expected PDF version 1.6, found {pdf.pdf_version!r}."
        assert not pdf.is_encrypted, "PDF/X-4 prohibits encryption."
        trailer_id = pdf.trailer.get("/ID")
        assert trailer_id is not None and len(trailer_id) == 2, "Trailer /ID must be a 2-element array."

        assert len(pdf.pages) == 1, f"Expected 1 page, found {len(pdf.pages)}."
        page = pdf.pages[0]

        # 2. Page boxes and Transparency Blending /Group
        assert "/MediaBox" in page, "Page is missing /MediaBox."
        assert "/TrimBox" in page, "Page is missing /TrimBox."
        assert "/ArtBox" not in page, "PDF/X-4 forbids having both /TrimBox and /ArtBox."
        for forbidden_page_key in ("/Trans", "/AA", "/PresSteps"):
            assert forbidden_page_key not in page, (
                f"PDF/X-4 forbids presentation/action key {forbidden_page_key}."
            )

        group = page.get("/Group")
        assert group is not None, "Page is missing /Group transparency dictionary."
        assert group.get("/S") == pikepdf.Name.Transparency, "Page /Group /S must be /Transparency."
        group_cs = group.get("/CS")
        assert (
            group_cs is not None
            and len(group_cs) == 2
            and group_cs[0] == pikepdf.Name.ICCBased
        ), "Page /Group /CS must be an [/ICCBased <stream>] color space."

        # 3. Every font in /Resources /Font is embedded and has spec-compliant /ToUnicode CMap blocks
        resources = page.get("/Resources")
        assert resources is not None and "/Font" in resources, "Page /Resources /Font is missing."
        fonts = resources["/Font"]
        assert len(fonts) >= 1, "Page /Resources /Font must contain at least one embedded font."
        for font_name, font_obj in fonts.items():
            assert _font_has_embedded_stream(font_obj), (
                f"Font {font_name} ({font_obj.get('/BaseFont')}) is not embedded!"
            )
            if "/ToUnicode" in font_obj:
                _assert_valid_tounicode_cmap(
                    font_obj["/ToUnicode"].read_bytes(),
                    f"{font_name} ({font_obj.get('/BaseFont')})",
                )

        # 4. Image XObject has /ICCBased /ColorSpace, expected /Intent, and bit-exact lossless payload
        assert "/XObject" in resources and "/Im0" in resources["/XObject"], "Image XObject /Im0 missing."
        im0 = resources["/XObject"]["/Im0"]
        im0_cs = im0.get("/ColorSpace")
        assert (
            im0_cs is not None and len(im0_cs) == 2 and im0_cs[0] == pikepdf.Name.ICCBased
        ), "Image XObject /ColorSpace must be [/ICCBased <stream>]."
        assert im0.get("/Intent") == expected_image_intent, (
            f"Image XObject /Intent must be {expected_image_intent}; found {im0.get('/Intent')!r}."
        )
        assert im0.get("/Filter") == expected_image.pdf_filter, (
            f"Expected Image XObject /Filter {expected_image.pdf_filter}, got {im0.get('/Filter')}."
        )
        assert int(im0.get("/BitsPerComponent")) == expected_image.bits_per_component, (
            f"Expected /BitsPerComponent {expected_image.bits_per_component}, "
            f"got {im0.get('/BitsPerComponent')}."
        )
        assert int(im0.get("/Width")) == expected_image.width_px, "Image XObject /Width mismatch."
        assert int(im0.get("/Height")) == expected_image.height_px, "Image XObject /Height mismatch."

        if expected_image.source_format == "JPEG":
            raw_stream = im0.read_raw_bytes()
            assert hashlib.sha256(raw_stream).digest() == expected_image.audit_payload_sha256, (
                "Image XObject raw JPEG stream bytes were altered!"
            )
        else:
            decoded_pixels = im0.read_bytes()
            assert len(decoded_pixels) == expected_image.audit_decoded_byte_len, (
                "Decoded TIFF /FlateDecode byte length mismatch!"
            )
            assert hashlib.sha256(decoded_pixels).digest() == expected_image.audit_payload_sha256, (
                "Decoded TIFF RGB pixel bytes were altered!"
            )

        # 5. Content stream audit: zero bare device color ops AND verified active ICC color state
        forbidden_device_ops = {
            pikepdf.Operator("rg"),
            pikepdf.Operator("RG"),
            pikepdf.Operator("g"),
            pikepdf.Operator("G"),
            pikepdf.Operator("k"),
            pikepdf.Operator("K"),
        }
        state_stack: list[tuple[str | None, str | None]] = []
        active_fill_cs: str | None = None
        active_ri: str | None = None

        fill_or_text_ops = {
            pikepdf.Operator("f"),
            pikepdf.Operator("F"),
            pikepdf.Operator("f*"),
            pikepdf.Operator("Tj"),
            pikepdf.Operator("TJ"),
            pikepdf.Operator("'"),
            pikepdf.Operator('"'),
        }

        for operands, operator in pikepdf.parse_content_stream(page):
            assert operator not in forbidden_device_ops, (
                f"Forbidden bare device color operator {operator} found in page content stream!"
            )
            if operator == pikepdf.Operator("q"):
                state_stack.append((active_fill_cs, active_ri))
            elif operator == pikepdf.Operator("Q"):
                assert state_stack, "Unbalanced Q operator in content stream."
                active_fill_cs, active_ri = state_stack.pop()
            elif operator == pikepdf.Operator("cs") and operands:
                active_fill_cs = str(operands[0])
            elif operator == pikepdf.Operator("ri") and operands:
                active_ri = str(operands[0])
            elif operator == pikepdf.Operator("Do") and operands and str(operands[0]) == "/Im0":
                assert active_ri == str(expected_image_intent), (
                    f"Image /Im0 Do painted with rendering intent {active_ri!r} "
                    f"instead of {str(expected_image_intent)!r}."
                )
            elif operator in fill_or_text_ops:
                assert active_fill_cs == "/CS_sRGB", (
                    f"Operator {operator} painted with fill color space {active_fill_cs!r} instead of /CS_sRGB."
                )
                assert active_ri == "/RelativeColorimetric", (
                    f"Operator {operator} painted with rendering intent {active_ri!r} "
                    f"instead of /RelativeColorimetric."
                )

        assert not state_stack, "Unbalanced q/Q graphics state stack in content stream."

        # 6. Catalog /OutputIntents (/S /GTS_PDFX), /Info /Trapped /False, and uncompressed XMP /Metadata
        assert (
            pdf.docinfo.get("/Trapped") == pikepdf.Name("/False")
            and str(pdf.docinfo.get("/Trapped")) == "/False"
        ), f"/Info /Trapped must be Name /False; found {pdf.docinfo.get('/Trapped')!r}."

        output_intents = pdf.Root.get("/OutputIntents")
        assert output_intents is not None and len(output_intents) >= 1, "/Catalog /OutputIntents missing."
        oi = output_intents[0]
        assert oi.get("/S") == pikepdf.Name.GTS_PDFX, "/OutputIntent /S must be /GTS_PDFX."
        dest_profile = oi.get("/DestOutputProfile")
        assert dest_profile is not None and "/N" in dest_profile, "/DestOutputProfile stream missing /N."

        metadata = pdf.Root.get("/Metadata")
        assert metadata is not None, "/Catalog /Metadata XMP stream missing."
        assert metadata.get("/Type") == pikepdf.Name.Metadata, "/Metadata /Type must be /Metadata."
        assert metadata.get("/Subtype") == pikepdf.Name.XML, "/Metadata /Subtype must be /XML."
        assert "/Filter" not in metadata, "PDF/X-4 requires /Catalog /Metadata XMP stream to be uncompressed."
        xmp_text = metadata.read_bytes().decode("utf-8")
        assert "PDF/X-4" in xmp_text and "GTS_PDFXVersion" in xmp_text, (
            "XMP /Metadata is missing pdfxid:GTS_PDFXVersion = PDF/X-4."
        )


# ==============================================================================
# Single-Sheet End-to-End Generation Pipeline
# ==============================================================================

def create_unique_temp_output_dir(source_parent_dir: Path, base_name: str = "temp") -> Path:
    """Create and return a unique 'temp', 'temp (1)', 'temp (2)', ... folder in source_parent_dir."""
    source_parent_dir.mkdir(parents=True, exist_ok=True)
    idx = 0
    while True:
        folder_name = base_name if idx == 0 else f"{base_name} ({idx})"
        candidate = source_parent_dir / folder_name
        try:
            candidate.mkdir(parents=False, exist_ok=False)
            return candidate
        except FileExistsError:
            idx += 1


def generate_calendar_sheet_pdf(
    *,
    slot: int,
    source_image_path: Path,
    output_pdf_path: Path | None = None,
    output_dir_resolver: Callable[[Path], Path] | None = None,
    calendar_year: int,
    location: str,
    srgb_icc: ICCProfileInfo,
    output_icc: ICCProfileInfo,
    font_sizing: FontSizing | None = None,
    image_rendering_intent: str = DEFAULT_IMAGE_RENDERING_INTENT,
    layout_spec: CalendarLayoutSpec | None = None,
) -> GeneratedSheetResult:
    """Generate and self-audit a single PDF/X-4 calendar sheet (slot 1..12 or cover 13)."""
    resolved_layout = (
        resolve_calendar_layout(DEFAULT_LAYOUT_NAME) if layout_spec is None else layout_spec
    )
    resolved_sizing = (
        register_font_and_compute_sizing(resolved_layout.text_target_height_mm)
        if font_sizing is None
        else font_sizing
    )
    resolved_image_intent = resolve_image_rendering_intent(image_rendering_intent)

    page_w_pt = resolved_layout.page_width_mm * PT_PER_MM
    page_h_pt = resolved_layout.page_height_mm * PT_PER_MM
    trim_inset_pt = TRIM_INSET_MM * PT_PER_MM
    rect_h_pt = resolved_layout.rectangle_height_mm * PT_PER_MM
    bottom_bleed_pt = resolved_layout.text_bottom_bleed_offset_mm * PT_PER_MM
    usable_width_pt = page_w_pt - 2.0 * (HORIZONTAL_MARGIN_MM * PT_PER_MM)

    layout = build_and_validate_sheet_layout(
        year=calendar_year,
        slot=slot,
        location=location,
        font_sizing=resolved_sizing,
        usable_width_pt=usable_width_pt,
        layout_spec=resolved_layout,
    )

    validated_image = load_and_validate_image(source_image_path)

    overlay_pdf_bytes = build_reportlab_overlay_pdf(
        page_w_pt=page_w_pt,
        page_h_pt=page_h_pt,
        rect_h_pt=rect_h_pt,
        font_sizing=resolved_sizing,
        layout=layout,
        bottom_bleed_pt=bottom_bleed_pt,
    )

    if slot == 13:
        doc_title = f"Photo Calendar - Cover {calendar_year} ({location})"
    else:
        doc_title = f"Photo Calendar - {layout.display_label} {calendar_year} ({location})"

    # Assemble and audit entirely in memory (io.BytesIO) before creating/writing to disk
    pdf_bytes = assemble_pdfx4_document(
        overlay_pdf_bytes=overlay_pdf_bytes,
        input_image=validated_image,
        srgb_icc=srgb_icc,
        output_icc=output_icc,
        page_w_pt=page_w_pt,
        page_h_pt=page_h_pt,
        trim_inset_pt=trim_inset_pt,
        document_title=doc_title,
        seed_tag=(
            f"{calendar_year}-slot{slot:02d}|{location}|"
            f"{resolved_layout.name}|{resolved_image_intent}"
        ),
        image_rendering_intent=resolved_image_intent,
    )
    self_audit_pdfx4(pdf_bytes, validated_image, expected_image_intent=resolved_image_intent)

    if output_pdf_path is not None:
        target_pdf_path = output_pdf_path
        target_pdf_path.parent.mkdir(parents=True, exist_ok=True)
    elif output_dir_resolver is not None:
        out_dir = output_dir_resolver(source_image_path.parent)
        target_pdf_path = out_dir / f"{source_image_path.stem}.pdf"
    else:
        out_dir = create_unique_temp_output_dir(source_image_path.parent)
        target_pdf_path = out_dir / f"{source_image_path.stem}.pdf"

    try:
        target_pdf_path.write_bytes(pdf_bytes)
    except PermissionError as exc:
        raise PermissionError(
            f"Cannot write '{target_pdf_path}' because the file is locked or open in another "
            f"application (such as a PDF viewer). Please close it and try again."
        ) from exc

    self_audit_pdfx4(target_pdf_path, validated_image, expected_image_intent=resolved_image_intent)

    return GeneratedSheetResult(
        slot_label=SLOT_ENGLISH_LABELS[slot],
        output_pdf_path=target_pdf_path,
        source_format=validated_image.source_format,
        bits_per_component=validated_image.bits_per_component,
        source_icc_description=validated_image.icc_info.description,
    )


# ==============================================================================
# Ghostscript PDF Diagnosis & 24-Bit (8-Bit/Channel) LZW TIFF Rasterization
# ==============================================================================

class GhostscriptCancelledError(Exception):
    """Raised when an in-flight Ghostscript invocation is cancelled by the user."""


def _coerce_printer_dpi(resolution_dpi: int | PrinterDpi) -> PrinterDpi:
    """Coerce an int DPI or PrinterDpi instance into a validated PrinterDpi."""
    if isinstance(resolution_dpi, PrinterDpi):
        return resolution_dpi
    if isinstance(resolution_dpi, int) and not isinstance(resolution_dpi, bool):
        return PrinterDpi(xdpi=resolution_dpi, ydpi=resolution_dpi)
    raise TypeError(f"Expected int or PrinterDpi for resolution_dpi; got {resolution_dpi!r}.")


def build_ghostscript_diagnosis_args(ghostscript_path: Path, pdf_path: Path) -> list[str]:
    """Build Ghostscript command-line arguments for PDF diagnosis (-dPDFINFO)."""
    return [
        str(ghostscript_path),
        "-dBATCH",
        "-dNOPAUSE",
        "-sDEVICE=nullpage",
        "-dPDFINFO",
        "-f",
        str(pdf_path),
    ]


def build_ghostscript_rasterize_args(
    ghostscript_path: Path,
    pdf_path: Path,
    output_tiff_path: Path,
    resolution_dpi: int | PrinterDpi,
    *,
    black_point_compensation: bool = DEFAULT_BLACK_POINT_COMPENSATION,
) -> list[str]:
    """Build Ghostscript command-line arguments for 24-bit (8-bit/channel) LZW TIFF rasterization."""
    resolved_dpi = _coerce_printer_dpi(resolution_dpi)
    # Escape literal '%' as '%%' because Ghostscript parses -sOutputFile as a printf format string
    gs_safe_output_tif = str(output_tiff_path).replace("%", "%%")
    bpc_arg = "-dBlackPtComp=1" if black_point_compensation else "-dBlackPtComp=0"
    return [
        str(ghostscript_path),
        "-dBATCH",
        "-dNOPAUSE",
        "-sDEVICE=tiff24nc",
        "-sCompression=lzw",
        resolved_dpi.ghostscript_r_flag,
        "-dTextAlphaBits=1",
        "-dGraphicsAlphaBits=1",
        "-dUsePDFX3Profile=0",
        bpc_arg,
        f"-sOutputFile={gs_safe_output_tif}",
        "-f",
        str(pdf_path),
    ]


def _append_ghostscript_log_entry(
    log_path: Path,
    *,
    stage_title: str,
    command: list[str],
    returncode: int,
    console_output: str,
) -> None:
    """Append one Ghostscript invocation's command, exit status, and console output to calendar.log."""
    timestamp = datetime.datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %z")
    cmd_display = subprocess.list2cmdline(command)
    normalized_output = console_output.replace("\r\n", "\n")
    if normalized_output and not normalized_output.endswith("\n"):
        normalized_output += "\n"

    entry = (
        f"{'=' * 80}\n"
        f"[{timestamp}] {stage_title}\n"
        f"Command: {cmd_display}\n"
        f"Exit code: {returncode}\n"
        f"{'-' * 80}\n"
        f"{normalized_output}"
        f"\n"
    )
    _append_raw_calendar_log_block(log_path, entry)


def _decode_console_bytes(raw_bytes: bytes) -> str:
    """Decode Ghostscript console output line-by-line as UTF-8 with Windows-1252 fallback."""
    if not raw_bytes:
        return ""
    decoded_lines: list[str] = []
    for raw_line in raw_bytes.splitlines(keepends=True):
        try:
            decoded_lines.append(raw_line.decode("utf-8"))
        except UnicodeDecodeError:
            decoded_lines.append(raw_line.decode("cp1252", errors="replace"))
    return "".join(decoded_lines)


def _invoke_ghostscript_command(
    command: list[str],
    *,
    cancel_event: threading.Event | None = None,
) -> tuple[int, str]:
    """Execute Ghostscript without flashing a console window and capture combined stdout/stderr."""
    if cancel_event is not None and cancel_event.is_set():
        raise GhostscriptCancelledError()

    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
    proc = subprocess.Popen(
        command,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        creationflags=creation_flags,
    )

    try:
        if cancel_event is None:
            raw_output, _ = proc.communicate()
            return proc.returncode, _decode_console_bytes(raw_output or b"")

        while True:
            try:
                raw_output, _ = proc.communicate(timeout=0.2)
                return proc.returncode, _decode_console_bytes(raw_output or b"")
            except subprocess.TimeoutExpired:
                if cancel_event.is_set():
                    proc.kill()
                    proc.communicate()
                    raise GhostscriptCancelledError() from None
    finally:
        if proc.poll() is None:
            try:
                proc.kill()
            except OSError:
                pass
            try:
                proc.communicate()
            except Exception:
                pass


def diagnose_and_rasterize_pdf_with_ghostscript(
    *,
    ghostscript_path: Path,
    pdf_path: Path,
    resolution_dpi: int | PrinterDpi,
    black_point_compensation: bool = DEFAULT_BLACK_POINT_COMPENSATION,
    output_tiff_path: Path | None = None,
    log_path: Path | None = None,
    cancel_event: threading.Event | None = None,
    on_stage: Callable[[str], None] | None = None,
) -> tuple[Path, Path]:
    """Run Ghostscript diagnosis (-dPDFINFO) and 24-bit (8-bit/channel) LZW TIFF rasterization, logging both to calendar.log."""
    if not ghostscript_path.is_file():
        raise FileNotFoundError(
            f"Selected Ghostscript executable does not exist on disk: {ghostscript_path}"
        )
    if not pdf_path.is_file():
        raise FileNotFoundError(f"PDF file to rasterize does not exist on disk: {pdf_path}")
    resolved_dpi = _coerce_printer_dpi(resolution_dpi)

    resolved_tiff_path = pdf_path.with_suffix(".tiff") if output_tiff_path is None else output_tiff_path
    resolved_log_path = (
        pdf_path.parent / CALENDAR_LOG_FILENAME if log_path is None else log_path
    )

    # 1. Diagnostic pass (-sDEVICE=nullpage -dPDFINFO)
    if on_stage is not None:
        on_stage("diagnosis")
    diag_cmd = build_ghostscript_diagnosis_args(ghostscript_path, pdf_path)
    diag_rc, diag_out = _invoke_ghostscript_command(diag_cmd, cancel_event=cancel_event)
    _append_ghostscript_log_entry(
        resolved_log_path,
        stage_title=f"Diagnosis (-dPDFINFO): {pdf_path.name}",
        command=diag_cmd,
        returncode=diag_rc,
        console_output=diag_out,
    )
    if diag_rc != 0:
        tail = "\n".join(diag_out.strip().splitlines()[-12:])
        detail = f"\n\n{tail}" if tail else ""
        raise RuntimeError(
            f"Ghostscript diagnosis failed for '{pdf_path.name}' (exit code {diag_rc}). "
            f"See '{resolved_log_path}' for full output.{detail}"
        )

    # 2. Rasterization pass (-sDEVICE=tiff24nc -sCompression=lzw -r<dpi>)
    if on_stage is not None:
        on_stage("rasterize")
    raster_cmd = build_ghostscript_rasterize_args(
        ghostscript_path=ghostscript_path,
        pdf_path=pdf_path,
        output_tiff_path=resolved_tiff_path,
        resolution_dpi=resolved_dpi,
        black_point_compensation=black_point_compensation,
    )
    try:
        raster_rc, raster_out = _invoke_ghostscript_command(raster_cmd, cancel_event=cancel_event)
    except GhostscriptCancelledError:
        try:
            if resolved_tiff_path.is_file():
                resolved_tiff_path.unlink()
        except OSError:
            pass
        raise

    _append_ghostscript_log_entry(
        resolved_log_path,
        stage_title=(
            f"Rasterization (tiff24nc, {resolved_dpi.display_label}): "
            f"{pdf_path.name} -> {resolved_tiff_path.name}"
        ),
        command=raster_cmd,
        returncode=raster_rc,
        console_output=raster_out,
    )
    if raster_rc != 0:
        tail = "\n".join(raster_out.strip().splitlines()[-12:])
        detail = f"\n\n{tail}" if tail else ""
        raise RuntimeError(
            f"Ghostscript rasterization failed for '{pdf_path.name}' (exit code {raster_rc}). "
            f"See '{resolved_log_path}' for full output.{detail}"
        )

    if not resolved_tiff_path.is_file() or resolved_tiff_path.stat().st_size == 0:
        raise RuntimeError(
            f"Ghostscript exited with code 0 for '{pdf_path.name}', "
            f"but expected TIFF output was not created: {resolved_tiff_path}"
        )

    return resolved_tiff_path, resolved_log_path


def format_batch_completion_summary(
    *,
    results: list[GeneratedSheetResult],
    calendar_year: int,
    output_profile_desc: str,
    printer_dpi: PrinterDpi,
    printer_name: str | None = None,
) -> str:
    """Format the end-of-batch PDF/X-4, Ghostscript rasterization, and GDI printing summary block."""
    any_printed = any(res.print_result is not None for res in results)
    verb = "Generated, verified, rasterized, and printed" if any_printed else "Generated, verified, and rasterized"
    lines = [
        f"{verb} {len(results)} sheet(s) for {calendar_year} ({printer_dpi.display_label}):",
        f"OutputIntent: {output_profile_desc}",
    ]
    if printer_name:
        lines.append(f"Printer: {printer_name}")
    lines.append("")

    for res in results:
        tiff_part = f", {res.output_tiff_path.name}" if res.output_tiff_path is not None else ""
        print_part = ""
        if res.print_result is not None:
            pr = res.print_result
            print_part = (
                f" [Print {pr.status}: job #{pr.job_id}, {pr.placement.orientation_label}, "
                f"pos=({pr.placement.x_px}, {pr.placement.y_px}) px]"
            )
        lines.append(
            f"• {res.slot_label} ({res.source_format} {res.bits_per_component}-bit, "
            f"{res.source_icc_description}) → {res.output_pdf_path.name}{tiff_part}{print_part}"
        )
    out_dirs = sorted({str(r.output_pdf_path.parent) for r in results})
    lines.append("")
    lines.append(f"Output folder(s) (includes {CALENDAR_LOG_FILENAME}):")
    for d in out_dirs:
        lines.append(f"  {d}")
    return "\n".join(lines)


def append_batch_completion_summary_to_logs(
    *,
    results: list[GeneratedSheetResult],
    calendar_year: int,
    output_profile_desc: str,
    printer_dpi: PrinterDpi,
    printer_name: str | None = None,
) -> None:
    """Append the batch completion summary to calendar.log in each output directory."""
    if not results:
        return

    summary_body = format_batch_completion_summary(
        results=results,
        calendar_year=calendar_year,
        output_profile_desc=output_profile_desc,
        printer_dpi=printer_dpi,
        printer_name=printer_name,
    )
    timestamp = datetime.datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %z")
    entry = (
        f"{'=' * 80}\n"
        f"[{timestamp}] PDF/X-4, Rasterization & Printing Complete\n"
        f"{'-' * 80}\n"
        f"{summary_body}\n\n"
    )

    log_paths = sorted(
        {
            res.calendar_log_path
            if res.calendar_log_path is not None
            else (res.output_pdf_path.parent / CALENDAR_LOG_FILENAME)
            for res in results
        },
        key=str,
    )
    for log_path in log_paths:
        _append_raw_calendar_log_block(log_path, entry)


# ==============================================================================
# UI Preview Thumbnail Helper (UI Preview Only — NEVER Used for PDF Embedding)
# ==============================================================================

def load_ui_preview_thumbnail(image_path: Path, box_w: int, box_h: int) -> tuple[Image.Image, str]:
    """Build a downscaled 8-bit RGB Pillow preview thumbnail for a JPEG or 8/16-bit TIFF."""
    ext = image_path.suffix.lower()
    info_summary = image_path.name

    if ext in TIFF_EXTENSIONS:
        with tifffile.TiffFile(image_path) as tf:
            page = tf.pages[0]
            arr = page.asarray()
            planar_config = int(page.planarconfig) if page.planarconfig is not None else 1
            if planar_config == 2 and arr.ndim == 3 and arr.shape[0] in (3, 4):
                arr = np.moveaxis(arr, 0, -1)

            orig_h, orig_w = int(arr.shape[0]), int(arr.shape[1])
            raw_bps = page.bitspersample
            bps = int(raw_bps[0]) if isinstance(raw_bps, tuple) else int(raw_bps)

            if arr.dtype == np.uint16 or (arr.dtype.kind == "u" and arr.dtype.itemsize == 2):
                arr8 = (arr >> 8).astype(np.uint8)
            elif arr.dtype == np.uint8:
                arr8 = arr
            else:
                scaled = np.clip(arr.astype(np.float32), 0.0, 255.0).astype(np.uint8)
                arr8 = scaled

            if arr8.ndim == 2:
                pil_img = Image.fromarray(arr8, mode="L").convert("RGB")
            elif arr8.ndim == 3 and arr8.shape[2] >= 3:
                pil_img = Image.fromarray(np.ascontiguousarray(arr8[:, :, :3]), mode="RGB")
            else:
                raise ValueError(f"Unsupported TIFF preview shape {arr.shape}")

            info_summary = f"{image_path.name}\n{orig_w} × {orig_h} px ({bps}-bit TIFF)"
    else:
        with Image.open(image_path) as raw_img:
            orig_w, orig_h = raw_img.size
            transposed = ImageOps.exif_transpose(raw_img)
            pil_img = transposed.convert("RGB")
            info_summary = f"{image_path.name}\n{orig_w} × {orig_h} px (JPEG)"

    fitted = ImageOps.contain(pil_img, (max(16, box_w), max(16, box_h)), method=Image.Resampling.LANCZOS)
    return fitted, info_summary


# ==============================================================================
# Windows 11 High-DPI Initialization & Tkinter Tooltip / Thumbnail Widgets
# ==============================================================================

def configure_windows_high_dpi_and_appid() -> None:
    """Enable Per-Monitor v2 High-DPI awareness and set Windows 11 Taskbar AppUserModelID."""
    if sys.platform != "win32":
        return

    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
    except Exception:
        pass

    # 1. Per-Monitor v2 DPI awareness (Windows 10 1703+ / Windows 11)
    try:
        dpi_context_per_monitor_v2 = ctypes.c_void_p(-4)
        if ctypes.windll.user32.SetProcessDpiAwarenessContext(dpi_context_per_monitor_v2):
            return
    except Exception:
        pass

    # 2. Fallback: shcore PROCESS_PER_MONITOR_DPI_AWARE (2)
    try:
        if ctypes.windll.shcore.SetProcessDpiAwareness(2) == 0:
            return
    except Exception:
        pass

    # 3. Fallback: Vista+ system DPI aware
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def get_window_dpi(root: tk.Misc) -> float:
    """Query the physical monitor DPI for the Tk root window on Windows 11."""
    if sys.platform == "win32":
        try:
            user32 = ctypes.WinDLL("user32.dll", use_last_error=True)
            user32.GetDpiForWindow.argtypes = [wintypes.HWND]
            user32.GetDpiForWindow.restype = wintypes.UINT
            hwnd = int(root.winfo_id())
            dpi = int(user32.GetDpiForWindow(hwnd))
            if dpi >= 72:
                return float(dpi)
        except Exception:
            pass
    try:
        dpi_val = float(root.winfo_fpixels("1i"))
        if dpi_val >= 72.0:
            return dpi_val
    except Exception:
        pass
    return 96.0


def render_svg_icon_photoimages(root: tk.Misc) -> list[tk.PhotoImage]:
    """Render embedded APP_ICON_SVG to in-memory PNGs via resvg-py for Tk window & taskbar icons."""
    photos: list[tk.PhotoImage] = []
    for size_px in (64, 48, 32, 16):
        png_bytes = bytes(
            resvg_py.svg_to_bytes(
                svg_string=APP_ICON_SVG,
                width=size_px,
                height=size_px,
                skip_system_fonts=True,
            )
        )
        photos.append(tk.PhotoImage(master=root, data=png_bytes))
    return photos


_MD_INLINE_TOKEN_RE = re.compile(
    r"\*\*`([^`]+)`\*\*"      # **`bold code`**
    r"|`\*\*([^*]+)\*\*`"     # `**bold code**`
    r"|\*\*([^*]+)\*\*"       # **bold**
    r"|`([^`]+)`"             # `code`
    r"|\*([^*]+)\*"           # *italic*
)


def render_markdown_into_text_widget(
    text_widget: tk.Text,
    markdown_text: str,
    dpi_scale: float,
) -> None:
    """Render a lightweight Markdown subset (#, ##, -, **bold**, *italic*, `code`) into a tk.Text widget."""
    def _px(base_px: int) -> int:
        return round(base_px * dpi_scale)

    text_widget.configure(state=tk.NORMAL)
    text_widget.delete("1.0", tk.END)

    text_widget.tag_configure(
        "h1",
        font=("Segoe UI Semibold", 13),
        foreground="#0F172A",
        spacing1=_px(2),
        spacing3=_px(8),
    )
    text_widget.tag_configure(
        "h2",
        font=("Segoe UI Semibold", 10),
        foreground="#0F172A",
        spacing1=_px(10),
        spacing3=_px(4),
    )
    text_widget.tag_configure(
        "para",
        font=("Segoe UI", 9),
        foreground="#1E293B",
        spacing1=_px(2),
        spacing2=_px(2),
        spacing3=_px(4),
    )
    text_widget.tag_configure(
        "bullet",
        font=("Segoe UI", 9),
        foreground="#1E293B",
        lmargin1=_px(6),
        lmargin2=_px(20),
        spacing1=_px(2),
        spacing2=_px(2),
        spacing3=_px(4),
    )
    text_widget.tag_configure("bold", font=("Segoe UI", 9, "bold"), foreground="#0F172A")
    text_widget.tag_configure("italic", font=("Segoe UI", 9, "italic"))
    text_widget.tag_configure(
        "code",
        font=("Consolas", 9),
        foreground="#0F172A",
        background="#F1F5F9",
    )
    text_widget.tag_configure(
        "code_bold",
        font=("Consolas", 9, "bold"),
        foreground="#0F172A",
        background="#E2E8F0",
    )

    def _insert_inline(content: str, block_tag: str) -> None:
        pos = 0
        for match in _MD_INLINE_TOKEN_RE.finditer(content):
            if match.start() > pos:
                text_widget.insert(tk.END, content[pos : match.start()], (block_tag,))
            bold_code_1, bold_code_2, bold_txt, code_txt, italic_txt = match.groups()
            if bold_code_1 is not None or bold_code_2 is not None:
                token_str = bold_code_1 if bold_code_1 is not None else bold_code_2
                text_widget.insert(tk.END, token_str, (block_tag, "code_bold"))
            elif bold_txt is not None:
                text_widget.insert(tk.END, bold_txt, (block_tag, "bold"))
            elif code_txt is not None:
                text_widget.insert(tk.END, code_txt, (block_tag, "code"))
            elif italic_txt is not None:
                text_widget.insert(tk.END, italic_txt, (block_tag, "italic"))
            pos = match.end()
        if pos < len(content):
            text_widget.insert(tk.END, content[pos:], (block_tag,))

    lines = markdown_text.strip().splitlines()
    for idx, raw_line in enumerate(lines):
        stripped = raw_line.strip()
        if not stripped:
            continue
        if idx > 0 and text_widget.index("end-1c") != "1.0":
            text_widget.insert(tk.END, "\n")

        if stripped.startswith("# "):
            _insert_inline(stripped[2:].strip(), "h1")
        elif stripped.startswith("## "):
            _insert_inline(stripped[3:].strip(), "h2")
        elif stripped.startswith("- "):
            text_widget.insert(tk.END, "•  ", ("bullet", "bold"))
            _insert_inline(stripped[2:].strip(), "bullet")
        else:
            _insert_inline(stripped, "para")

    text_widget.configure(state=tk.DISABLED)


class HoverTooltip:
    """Lightweight Windows 11 style hover tooltip for full filenames and paths."""

    def __init__(self, widget: tk.Widget, text: str = "") -> None:
        self._widget = widget
        self.text = text
        self._tip_window: tk.Toplevel | None = None
        self._after_id: str | None = None
        widget.bind("<Enter>", self._on_enter, add="+")
        widget.bind("<Leave>", self._on_leave, add="+")
        widget.bind("<ButtonPress>", self._on_leave, add="+")

    def _on_enter(self, _event: tk.Event[tk.Misc]) -> None:
        self._cancel_scheduled()
        if self.text:
            self._after_id = self._widget.after(420, self._show)

    def _on_leave(self, _event: tk.Event[tk.Misc]) -> None:
        self._cancel_scheduled()
        self._hide()

    def _cancel_scheduled(self) -> None:
        if self._after_id is not None:
            try:
                self._widget.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None

    def _show(self) -> None:
        if self._tip_window is not None or not self.text:
            return
        x = self._widget.winfo_rootx() + 12
        y = self._widget.winfo_rooty() + self._widget.winfo_height() + 4
        tw = tk.Toplevel(self._widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        label = tk.Label(
            tw,
            text=self.text,
            justify=tk.LEFT,
            background="#1E293B",
            foreground="#F8FAFC",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=5,
            font=("Segoe UI", 9),
        )
        label.pack()
        self._tip_window = tw

    def _hide(self) -> None:
        if self._tip_window is not None:
            try:
                self._tip_window.destroy()
            except Exception:
                pass
            self._tip_window = None


class SlotThumbnailCard(ttk.Frame):
    """Single 3:2 landscape thumbnail slot card (January..December, Cover)."""

    def __init__(
        self,
        parent: tk.Widget,
        *,
        slot: int,
        slot_label: str,
        thumb_w: int,
        thumb_h: int,
        dpi_scale: float,
    ) -> None:
        super().__init__(parent, padding=(6, 6, 6, 6), style="Card.TFrame")
        self.slot = slot
        self.slot_label = slot_label
        self.thumb_w = thumb_w
        self.thumb_h = thumb_h
        self._dpi_scale = dpi_scale
        self._photo_image: ImageTk.PhotoImage | None = None

        self.canvas = tk.Canvas(
            self,
            width=thumb_w,
            height=thumb_h,
            highlightthickness=0,
            bd=0,
            background="#F8FAFC",
        )
        self.canvas.pack(anchor=tk.CENTER)

        self.month_label = ttk.Label(
            self,
            text=slot_label,
            style="SlotTitle.TLabel",
            anchor=tk.CENTER,
        )
        self.month_label.pack(fill=tk.X, pady=(5, 0))

        self.file_label = ttk.Label(
            self,
            text="Empty",
            style="SlotFileMuted.TLabel",
            anchor=tk.CENTER,
        )
        self.file_label.pack(fill=tk.X)

        self._canvas_tooltip = HoverTooltip(self.canvas, "")
        self._file_tooltip = HoverTooltip(self.file_label, "")

        self.show_empty()

    def show_empty(self) -> None:
        """Render crisp bordered placeholder box with corner-to-corner diagonal cross."""
        self._photo_image = None
        w, h = self.thumb_w, self.thumb_h
        line_w = max(1, round(1.2 * self._dpi_scale))

        self.canvas.configure(background="#F8FAFC")
        self.canvas.delete("all")
        self.canvas.create_line(
            2, 2, w - 3, h - 3,
            fill="#CBD5E1",
            width=line_w,
        )
        self.canvas.create_line(
            w - 3, 2, 2, h - 3,
            fill="#CBD5E1",
            width=line_w,
        )
        self.canvas.create_rectangle(
            1, 1, w - 2, h - 2,
            outline="#94A3B8",
            width=max(1, round(1.0 * self._dpi_scale)),
        )
        self.file_label.configure(text="Empty", style="SlotFileMuted.TLabel")
        empty_tip = f"Slot {self.slot:02d} ({self.slot_label}) — no image loaded"
        self._canvas_tooltip.text = empty_tip
        self._file_tooltip.text = empty_tip

    def show_image(self, image_path: Path, pil_preview: Image.Image, info_summary: str) -> None:
        """Render scaled preview thumbnail inside the 3:2 frame with truncated filename & tooltip."""
        w, h = self.thumb_w, self.thumb_h
        self._photo_image = ImageTk.PhotoImage(pil_preview, master=self.canvas)

        self.canvas.configure(background="#E2E8F0")
        self.canvas.delete("all")
        self.canvas.create_image(w // 2, h // 2, image=self._photo_image, anchor=tk.CENTER)
        self.canvas.create_rectangle(
            1, 1, w - 2, h - 2,
            outline="#64748B",
            width=max(1, round(1.0 * self._dpi_scale)),
        )

        display_name = self._truncate_filename(image_path.name, max_chars=22)
        self.file_label.configure(text=display_name, style="SlotFileLoaded.TLabel")
        full_tip = f"Slot {self.slot:02d} ({self.slot_label})\n{info_summary}\n{image_path}"
        self._canvas_tooltip.text = full_tip
        self._file_tooltip.text = full_tip

    @staticmethod
    def _truncate_filename(filename: str, max_chars: int = 22) -> str:
        if len(filename) <= max_chars:
            return filename
        keep_head = max(8, (max_chars - 1) // 2)
        keep_tail = max(6, max_chars - 1 - keep_head)
        return f"{filename[:keep_head]}…{filename[-keep_tail:]}"


# ==============================================================================
# Main Windows 11 Tkinter GUI Application
# ==============================================================================

class PhotoCalendarApp:
    """Single-window Windows 11 High-DPI Photo Calendar PDF/X-4, Ghostscript & GDI printer GUI."""

    def __init__(
        self,
        root: tk.Tk,
        *,
        config_path: Path = CONFIG_FILE_PATH,
        persist_config_on_close: bool = True,
    ) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self._config_path = config_path
        self._persist_config_on_close = persist_config_on_close

        # Resolve High-DPI scaling
        self.root.update_idletasks()
        self.dpi = get_window_dpi(self.root)
        self.dpi_scale = max(1.0, self.dpi / 96.0)
        try:
            self.root.tk.call("tk", "scaling", self.dpi / 72.0)
        except Exception:
            pass

        # Render embedded SVG icon to PNGs and set window/taskbar icon
        self._icon_images: list[tk.PhotoImage] = []
        try:
            self._icon_images = render_svg_icon_photoimages(self.root)
            if self._icon_images:
                self.root.iconphoto(True, *self._icon_images)
        except Exception as exc:
            LOGGER.warning("Could not apply SVG window icon: %s", exc)

        # Application state
        self.slot_paths: dict[int, Path] = {}
        self.calendar_year: int = determine_target_calendar_year()
        self._last_image_dir: Path | None = None
        self._is_generating: bool = False
        self._cancel_event = threading.Event()
        self._worker_queue: queue.Queue[tuple[object, ...]] = queue.Queue()
        self._worker_thread: threading.Thread | None = None
        self._help_window: tk.Toplevel | None = None

        # Progressive thumbnail loader state
        self._is_loading_thumbnails: bool = False
        self._thumb_generation_id: int = 0
        self._thumb_loaded_in_batch: int = 0
        self._thumb_preview_errors: list[str] = []
        self._thumb_queue: queue.Queue[tuple[object, ...]] = queue.Queue()
        self._thumb_thread: threading.Thread | None = None

        # Load persisted GUI configuration (or first-run defaults if config.json does not exist)
        loaded_cfg = load_app_config(self._config_path)
        self._printer_settings: dict[str, PrinterDriverSettings] = dict(loaded_cfg.printer_settings)

        # Tk Variables
        self.country_var = tk.StringVar(master=self.root, value=loaded_cfg.country_region)
        self.layout_var = tk.StringVar(master=self.root, value=loaded_cfg.layout)
        self.profile_path_var = tk.StringVar(
            master=self.root, value=loaded_cfg.printer_colour_profile
        )
        self.image_rendering_intent_var = tk.StringVar(
            master=self.root, value=loaded_cfg.rendering_intent_images
        )
        self.black_point_compensation_var = tk.BooleanVar(
            master=self.root, value=loaded_cfg.black_point_compensation
        )
        self.ghostscript_path_var = tk.StringVar(
            master=self.root, value=loaded_cfg.ghostscript_path
        )
        self.printer_var = tk.StringVar(master=self.root, value=loaded_cfg.printer)
        self.printer_summary_var = tk.StringVar(master=self.root, value="")
        self.year_display_var = tk.StringVar(
            master=self.root,
            value=f"{self.calendar_year}",
        )
        self.slot_summary_var = tk.StringVar(master=self.root, value="0 of 13 slots loaded")
        self.status_var = tk.StringVar(
            master=self.root,
            value="Ready — load JPEG or TIFF images named month01..month13.",
        )

        self._configure_styles()
        self._build_ui()
        self._populate_printers(loaded_cfg.printer)
        self._refresh_printer_settings_summary()
        self._refresh_path_tooltips()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close_requested)

    def _px(self, base_px: int) -> int:
        return round(base_px * self.dpi_scale)

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        if "vista" in style.theme_names():
            style.theme_use("vista")

        for std_font_name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            try:
                f = tkfont.nametofont(std_font_name)
                f.configure(family="Segoe UI", size=9)
            except Exception:
                pass

        self.root.configure(background="#F1F5F9")
        style.configure("App.TFrame", background="#F1F5F9")
        style.configure("Card.TFrame", background="#FFFFFF", relief="solid", borderwidth=1)
        style.configure(
            "HeaderTitle.TLabel",
            background="#F1F5F9",
            foreground="#0F172A",
            font=("Segoe UI Semibold", 13),
        )
        style.configure(
            "HeaderMeta.TLabel",
            background="#F1F5F9",
            foreground="#475569",
            font=("Segoe UI", 9),
        )
        style.configure(
            "SlotTitle.TLabel",
            background="#FFFFFF",
            foreground="#0F172A",
            font=("Segoe UI Semibold", 9),
        )
        style.configure(
            "SlotFileMuted.TLabel",
            background="#FFFFFF",
            foreground="#94A3B8",
            font=("Segoe UI", 8),
        )
        style.configure(
            "SlotFileLoaded.TLabel",
            background="#FFFFFF",
            foreground="#334155",
            font=("Segoe UI", 8),
        )
        style.configure(
            "YearValue.TLabel",
            foreground="#0F172A",
            font=("Segoe UI Semibold", 10),
        )
        style.configure(
            "Status.TLabel",
            background="#F1F5F9",
            foreground="#334155",
            font=("Segoe UI", 9),
        )
        style.configure(
            "PrinterMeta.TLabel",
            foreground="#475569",
            font=("Segoe UI", 8),
        )
        style.configure(
            "Primary.TButton",
            font=("Segoe UI Semibold", 10),
            padding=(self._px(14), self._px(5)),
        )
        style.configure(
            "Toolbar.TButton",
            font=("Segoe UI", 9),
            padding=(self._px(10), self._px(4)),
        )

    def _build_ui(self) -> None:
        pad_outer = self._px(14)
        main = ttk.Frame(self.root, padding=(pad_outer, pad_outer, pad_outer, pad_outer), style="App.TFrame")
        main.pack(fill=tk.BOTH, expand=True)

        # 1. Top Toolbar
        toolbar = ttk.Frame(main, style="App.TFrame")
        toolbar.pack(fill=tk.X, pady=(0, self._px(10)))

        title_lbl = ttk.Label(toolbar, text="Calendar Sheets (Months 01–12 & Cover)", style="HeaderTitle.TLabel")
        title_lbl.pack(side=tk.LEFT)

        self.help_btn = ttk.Button(
            toolbar,
            text="Help",
            style="Toolbar.TButton",
            command=self.on_show_help,
        )
        self.help_btn.pack(side=tk.RIGHT, padx=(self._px(6), 0))

        self.clear_btn = ttk.Button(
            toolbar,
            text="Clear",
            style="Toolbar.TButton",
            command=self.on_clear_images,
        )
        self.clear_btn.pack(side=tk.RIGHT, padx=(self._px(6), 0))

        self.load_btn = ttk.Button(
            toolbar,
            text="Load Images…",
            style="Toolbar.TButton",
            command=self.on_load_images,
        )
        self.load_btn.pack(side=tk.RIGHT)

        slot_count_lbl = ttk.Label(toolbar, textvariable=self.slot_summary_var, style="HeaderMeta.TLabel")
        slot_count_lbl.pack(side=tk.RIGHT, padx=(0, self._px(14)))

        # 2. 13-Slot Thumbnail Grid (5 columns x 3 rows, 3:2 landscape thumbnails)
        grid_frame = ttk.Frame(main, style="App.TFrame")
        grid_frame.pack(fill=tk.X, pady=(0, self._px(12)))

        thumb_w = self._px(150)
        thumb_h = self._px(100)
        cols = 5
        for col_idx in range(cols):
            grid_frame.columnconfigure(col_idx, weight=1, uniform="slot_col")

        self.cards: dict[int, SlotThumbnailCard] = {}
        card_gap = self._px(5)
        for slot in range(1, 14):
            row_idx, col_idx = divmod(slot - 1, cols)
            card = SlotThumbnailCard(
                grid_frame,
                slot=slot,
                slot_label=SLOT_ENGLISH_LABELS[slot],
                thumb_w=thumb_w,
                thumb_h=thumb_h,
                dpi_scale=self.dpi_scale,
            )
            card.grid(
                row=row_idx,
                column=col_idx,
                padx=card_gap,
                pady=card_gap,
                sticky="nsew",
            )
            self.cards[slot] = card

        # 3. Configuration Panel
        cfg_frame = ttk.LabelFrame(
            main,
            text=" Print & Color Management Configuration ",
            padding=(self._px(12), self._px(8), self._px(12), self._px(10)),
        )
        cfg_frame.pack(fill=tk.X, pady=(0, self._px(10)))
        cfg_frame.columnconfigure(1, weight=1)
        cfg_frame.columnconfigure(3, weight=1)

        row_pad_y = self._px(4)
        lbl_pad_x = (0, self._px(8))

        # Row 0: Country / Region & Target Year
        ttk.Label(cfg_frame, text="Country / Region:").grid(
            row=0, column=0, sticky=tk.W, padx=lbl_pad_x, pady=row_pad_y
        )
        self.country_combo = ttk.Combobox(
            cfg_frame,
            textvariable=self.country_var,
            values=list(COUNTRY_OPTIONS),
            state="readonly",
        )
        self.country_combo.grid(row=0, column=1, sticky=tk.EW, padx=(0, self._px(18)), pady=row_pad_y)

        ttk.Label(cfg_frame, text="Calendar Year:").grid(
            row=0, column=2, sticky=tk.W, padx=lbl_pad_x, pady=row_pad_y
        )
        self.year_value_label = ttk.Label(
            cfg_frame,
            textvariable=self.year_display_var,
            style="YearValue.TLabel",
        )
        self.year_value_label.grid(row=0, column=3, sticky=tk.W, pady=row_pad_y)

        # Row 1: Layout
        ttk.Label(cfg_frame, text="Calendar Layout:").grid(
            row=1, column=0, sticky=tk.W, padx=lbl_pad_x, pady=row_pad_y
        )
        self.layout_combo = ttk.Combobox(
            cfg_frame,
            textvariable=self.layout_var,
            values=list(LAYOUT_OPTIONS),
            state="readonly",
        )
        self.layout_combo.grid(row=1, column=1, sticky=tk.EW, padx=(0, self._px(18)), pady=row_pad_y)

        # Row 2: Printer (Windows Local & Network Printers)
        ttk.Label(cfg_frame, text="Printer:").grid(
            row=2, column=0, sticky=tk.W, padx=lbl_pad_x, pady=row_pad_y
        )
        self.printer_combo = ttk.Combobox(
            cfg_frame,
            textvariable=self.printer_var,
            state="readonly",
        )
        self.printer_combo.grid(row=2, column=1, columnspan=3, sticky=tk.EW, pady=row_pad_y)
        self.printer_combo.bind("<<ComboboxSelected>>", self._on_printer_selected, add="+")

        # Row 3: Printer Settings button (directly below Printer selector) & read-only summary
        printer_cfg_row = ttk.Frame(cfg_frame)
        printer_cfg_row.grid(row=3, column=1, columnspan=3, sticky=tk.EW, pady=row_pad_y)

        self.printer_settings_btn = ttk.Button(
            printer_cfg_row,
            text="Printer Settings",
            style="Toolbar.TButton",
            command=self.on_printer_settings,
        )
        self.printer_settings_btn.pack(side=tk.LEFT)

        self.printer_summary_label = ttk.Label(
            printer_cfg_row,
            textvariable=self.printer_summary_var,
            style="PrinterMeta.TLabel",
        )
        self.printer_summary_label.pack(side=tk.LEFT, padx=(self._px(10), 0))

        # Row 4: Printer Colour Profile (Read-only path display + Browse…)
        ttk.Label(cfg_frame, text="Printer Colour Profile:").grid(
            row=4, column=0, sticky=tk.W, padx=lbl_pad_x, pady=row_pad_y
        )
        profile_row = ttk.Frame(cfg_frame)
        profile_row.grid(row=4, column=1, columnspan=3, sticky=tk.EW, pady=row_pad_y)
        profile_row.columnconfigure(0, weight=1)

        self.profile_entry = ttk.Entry(
            profile_row,
            textvariable=self.profile_path_var,
            state="readonly",
        )
        self.profile_entry.grid(row=0, column=0, sticky=tk.EW, padx=(0, self._px(8)))
        self._profile_tooltip = HoverTooltip(self.profile_entry, self.profile_path_var.get())

        self.browse_profile_btn = ttk.Button(
            profile_row,
            text="Browse…",
            style="Toolbar.TButton",
            command=self.on_browse_profile,
        )
        self.browse_profile_btn.grid(row=0, column=1, sticky=tk.E)

        # Row 5: Rendering Intent (images) & Black Point Compensation
        ttk.Label(cfg_frame, text="Rendering Intent (images):").grid(
            row=5, column=0, sticky=tk.W, padx=lbl_pad_x, pady=row_pad_y
        )
        self.rendering_intent_combo = ttk.Combobox(
            cfg_frame,
            textvariable=self.image_rendering_intent_var,
            values=list(IMAGE_RENDERING_INTENT_OPTIONS),
            state="readonly",
        )
        self.rendering_intent_combo.grid(
            row=5, column=1, sticky=tk.EW, padx=(0, self._px(18)), pady=row_pad_y
        )

        self.bpc_checkbutton = ttk.Checkbutton(
            cfg_frame,
            text="Black Point Compensation",
            variable=self.black_point_compensation_var,
        )
        self.bpc_checkbutton.grid(row=5, column=2, columnspan=2, sticky=tk.W, pady=row_pad_y)

        # Row 6: Ghostscript Path (Read-only path display + Browse…)
        ttk.Label(cfg_frame, text="Ghostscript Path:").grid(
            row=6, column=0, sticky=tk.W, padx=lbl_pad_x, pady=row_pad_y
        )
        gs_row = ttk.Frame(cfg_frame)
        gs_row.grid(row=6, column=1, columnspan=3, sticky=tk.EW, pady=row_pad_y)
        gs_row.columnconfigure(0, weight=1)

        self.ghostscript_entry = ttk.Entry(
            gs_row,
            textvariable=self.ghostscript_path_var,
            state="readonly",
        )
        self.ghostscript_entry.grid(row=0, column=0, sticky=tk.EW, padx=(0, self._px(8)))
        self._ghostscript_tooltip = HoverTooltip(
            self.ghostscript_entry, self.ghostscript_path_var.get()
        )

        self.browse_ghostscript_btn = ttk.Button(
            gs_row,
            text="Browse…",
            style="Toolbar.TButton",
            command=self.on_browse_ghostscript,
        )
        self.browse_ghostscript_btn.grid(row=0, column=1, sticky=tk.E)

        # 4. Footer: Progress Bar, Status Label, & "Create PDFs, Rasterize, and Print" Button
        footer = ttk.Frame(main, style="App.TFrame")
        footer.pack(fill=tk.X)
        footer.columnconfigure(0, weight=1)

        progress_col = ttk.Frame(footer, style="App.TFrame")
        progress_col.grid(row=0, column=0, sticky=tk.EW, padx=(0, self._px(14)))
        progress_col.columnconfigure(0, weight=1)

        self.progressbar = ttk.Progressbar(
            progress_col,
            orient=tk.HORIZONTAL,
            mode="determinate",
            maximum=100.0,
            value=0.0,
        )
        self.progressbar.grid(row=0, column=0, sticky=tk.EW, pady=(0, self._px(3)))

        self.status_label = ttk.Label(
            progress_col,
            textvariable=self.status_var,
            style="Status.TLabel",
        )
        self.status_label.grid(row=1, column=0, sticky=tk.W)

        self.create_pdfs_btn = ttk.Button(
            footer,
            text="Create PDFs, Rasterize, and Print",
            style="Primary.TButton",
            command=self.on_create_pdfs,
        )
        self.create_pdfs_btn.grid(row=0, column=1, sticky=tk.E)

        self.root.update_idletasks()
        req_w = self.root.winfo_reqwidth()
        req_h = self.root.winfo_reqheight()
        self.root.minsize(req_w, req_h)

    def _populate_printers(self, initial_printer: str = PLACEHOLDER_PRINTER) -> None:
        printers = enumerate_windows_printers()
        has_saved_printer = not _is_placeholder_or_empty(initial_printer, PLACEHOLDER_PRINTER)

        values = list(printers)
        if has_saved_printer and initial_printer not in values:
            values.append(initial_printer)

        self._has_printers = bool(values)
        if values:
            self.printer_combo.configure(values=values, state="readonly")
            self.printer_var.set(initial_printer if has_saved_printer else PLACEHOLDER_PRINTER)
        else:
            self.printer_combo.configure(values=[PLACEHOLDER_PRINTER], state="disabled")
            self.printer_var.set(PLACEHOLDER_PRINTER)

    def _get_selected_printer_name(self) -> str | None:
        raw = self.printer_var.get().strip()
        if _is_placeholder_or_empty(raw, PLACEHOLDER_PRINTER):
            return None
        return raw

    def _get_selected_profile_path(self) -> Path | None:
        raw = self.profile_path_var.get().strip()
        if _is_placeholder_or_empty(raw, PLACEHOLDER_PROFILE):
            return None
        return Path(raw)

    def _get_selected_ghostscript_path(self) -> Path | None:
        raw = self.ghostscript_path_var.get().strip()
        if _is_placeholder_or_empty(raw, PLACEHOLDER_GHOSTSCRIPT):
            return None
        return Path(raw)

    def _refresh_printer_settings_summary(self) -> None:
        printer_name = self._get_selected_printer_name()
        if printer_name is None:
            self.printer_summary_var.set("")
            return
        entry = self._printer_settings.get(printer_name)
        if entry is None:
            self.printer_summary_var.set("")
            return
        summary = entry.format_summary()
        self.printer_summary_var.set(summary)

    def _on_printer_selected(self, _event: tk.Event[tk.Misc] | None = None) -> None:
        self._refresh_printer_settings_summary()

    def _refresh_path_tooltips(self) -> None:
        profile_path = self._get_selected_profile_path()
        if profile_path is None:
            self._profile_tooltip.text = ""
        elif profile_path.is_file():
            try:
                icc_info = inspect_icc_profile(profile_path.read_bytes(), profile_path.stem)
                self._profile_tooltip.text = (
                    f"{profile_path}\nProfile: {icc_info.description} (/N={icc_info.num_components})"
                )
            except Exception:
                self._profile_tooltip.text = str(profile_path)
        else:
            self._profile_tooltip.text = str(profile_path)

        gs_path = self._get_selected_ghostscript_path()
        self._ghostscript_tooltip.text = str(gs_path) if gs_path is not None else ""

    def _get_toplevel_hwnd(self) -> int | None:
        if sys.platform != "win32":
            return None
        try:
            user32 = ctypes.WinDLL("user32.dll", use_last_error=True)
            user32.GetParent.argtypes = [wintypes.HWND]
            user32.GetParent.restype = wintypes.HWND
            hwnd = int(self.root.winfo_id())
            parent_hwnd = user32.GetParent(hwnd)
            return int(parent_hwnd) if parent_hwnd else hwnd
        except Exception:
            return None

    def on_printer_settings(self) -> None:
        if self._is_generating or self._is_loading_thumbnails:
            return

        printer_name = self._get_selected_printer_name()
        if printer_name is None:
            messagebox.showwarning(
                "Printer Required",
                "Please select a Printer before clicking Printer Settings.",
                parent=self.root,
            )
            return

        existing_entry = self._printer_settings.get(printer_name)
        saved_bytes = existing_entry.decode_devmode_bytes() if existing_entry is not None else None

        prev_status = self.status_var.get()
        self.status_var.set(f"Opening printer configuration for '{printer_name}'…")
        try:
            self.root.configure(cursor="watch")
        except Exception:
            pass
        self.root.update_idletasks()

        try:
            configured = printer_settings_interactive(
                parent_hwnd=self._get_toplevel_hwnd(),
                printer_name=printer_name,
                saved_devmode_bytes=saved_bytes,
            )
        except Exception as exc:
            self.status_var.set(prev_status)
            messagebox.showerror(
                "Printer Configuration Error",
                str(exc),
                parent=self.root,
            )
            return
        finally:
            try:
                self.root.configure(cursor="")
            except Exception:
                pass

        if configured is None:
            self.status_var.set(f"Printer configuration unchanged for '{printer_name}'.")
            return

        new_settings, dpi = configured
        self._printer_settings[printer_name] = new_settings
        self._refresh_printer_settings_summary()
        if self._persist_config_on_close:
            self.save_current_config()

        summary = new_settings.format_summary()
        if summary:
            self.status_var.set(f"Saved printer settings for '{printer_name}' ({summary}).")
        elif dpi is not None:
            self.status_var.set(
                f"Saved printer settings for '{printer_name}' ({dpi.display_label})."
            )
        else:
            self.status_var.set(f"Saved printer settings for '{printer_name}'.")

    def get_current_config(self) -> AppConfig:
        """Snapshot the current GUI configuration state for config.json persistence."""
        printer_val = self.printer_var.get().strip()
        profile_val = self.profile_path_var.get().strip()
        gs_val = self.ghostscript_path_var.get().strip()
        return AppConfig(
            country_region=self.country_var.get(),
            layout=self.layout_var.get(),
            printer=(
                PLACEHOLDER_PRINTER
                if _is_placeholder_or_empty(printer_val, PLACEHOLDER_PRINTER)
                else printer_val
            ),
            printer_settings=dict(self._printer_settings),
            printer_colour_profile=(
                PLACEHOLDER_PROFILE
                if _is_placeholder_or_empty(profile_val, PLACEHOLDER_PROFILE)
                else profile_val
            ),
            rendering_intent_images=self.image_rendering_intent_var.get(),
            black_point_compensation=bool(self.black_point_compensation_var.get()),
            ghostscript_path=(
                PLACEHOLDER_GHOSTSCRIPT
                if _is_placeholder_or_empty(gs_val, PLACEHOLDER_GHOSTSCRIPT)
                else gs_val
            ),
        )

    def save_current_config(self) -> None:
        """Save current GUI choices to config.json."""
        save_app_config(self.get_current_config(), self._config_path)

    def _update_slot_summary(self) -> None:
        count = len(self.slot_paths)
        self.slot_summary_var.set(f"{count} of 13 slots loaded")

    # --------------------------------------------------------------------------
    # Image Loading & Progressive Slot Thumbnail Population
    # --------------------------------------------------------------------------

    def on_load_images(self) -> None:
        if self._is_generating or self._is_loading_thumbnails:
            return

        pictures_dir = Path.home() / "Pictures"
        if self._last_image_dir and self._last_image_dir.is_dir():
            init_dir: str | None = str(self._last_image_dir)
        elif pictures_dir.is_dir():
            init_dir = str(pictures_dir)
        else:
            init_dir = str(Path.home())
        selected = filedialog.askopenfilenames(
            parent=self.root,
            title="Select Calendar Images (month01..month13)",
            initialdir=init_dir,
            filetypes=[
                ("JPEG & TIFF Images", "*.jpg *.jpeg *.tif *.tiff"),
                ("JPEG Images", "*.jpg *.jpeg"),
                ("TIFF Images", "*.tif *.tiff"),
                ("All Files", "*.*"),
            ],
        )
        if not selected:
            return

        paths = [Path(p) for p in selected]
        self._last_image_dir = paths[0].parent
        self.assign_image_files(paths, show_dialogs=True)

    def assign_image_files(self, paths: list[Path], *, show_dialogs: bool = True) -> None:
        """Parse filenames into slots 1..13 and populate thumbnail cards progressively."""
        if self._is_generating or self._is_loading_thumbnails:
            return

        unmatched_names: list[str] = []
        unsupported_ext_names: list[str] = []
        batch_slot_map: dict[int, list[Path]] = {}

        for path in paths:
            if path.suffix.lower() not in SUPPORTED_IMAGE_EXTENSIONS:
                unsupported_ext_names.append(path.name)
                continue

            slot = extract_slot_from_filename(path)
            if slot is None:
                unmatched_names.append(path.name)
                continue

            batch_slot_map.setdefault(slot, []).append(path)

        duplicate_warnings: list[str] = []
        queued_jobs: list[tuple[int, Path, int, int]] = []

        for slot in sorted(batch_slot_map):
            candidates = batch_slot_map[slot]
            chosen_path = candidates[-1]  # Keep the last one if multiple map to the same slot
            if len(candidates) > 1:
                names_list = ", ".join(p.name for p in candidates)
                duplicate_warnings.append(
                    f"Slot {slot:02d} ({SLOT_ENGLISH_LABELS[slot]}): {names_list} → kept '{chosen_path.name}'"
                )
            card = self.cards[slot]
            queued_jobs.append((slot, chosen_path, card.thumb_w - 4, card.thumb_h - 4))

        initial_warnings: list[str] = []
        if unsupported_ext_names:
            initial_warnings.append(
                "Skipped unsupported file extension(s) (expected .jpg, .jpeg, .tif, .tiff):\n  • "
                + "\n  • ".join(unsupported_ext_names)
            )
        if unmatched_names:
            initial_warnings.append(
                "Skipped filename(s) not matching month01..month13 (or month_01 / month-01):\n  • "
                + "\n  • ".join(unmatched_names)
            )
        if duplicate_warnings:
            initial_warnings.append(
                "Multiple files mapped to the same slot (kept the last file in selection):\n  • "
                + "\n  • ".join(duplicate_warnings)
            )

        if not queued_jobs:
            if initial_warnings and show_dialogs:
                messagebox.showwarning(
                    "Image Slot Assignment Warning",
                    "\n\n".join(initial_warnings),
                    parent=self.root,
                )
            return

        # Mark queued cards with an immediate "Loading…" caption and start progressive worker
        for slot, _chosen_path, _bw, _bh in queued_jobs:
            self.cards[slot].file_label.configure(text="Loading…", style="SlotFileMuted.TLabel")

        self._thumb_generation_id += 1
        gen_id = self._thumb_generation_id
        self._is_loading_thumbnails = True
        self._thumb_loaded_in_batch = 0
        self._thumb_preview_errors = []

        self.load_btn.configure(state="disabled")
        self.create_pdfs_btn.configure(state="disabled")
        self.progressbar.configure(maximum=float(len(queued_jobs)), value=0.0)
        first_slot_label = SLOT_ENGLISH_LABELS[queued_jobs[0][0]]
        self.status_var.set(f"Loading thumbnail 1/{len(queued_jobs)} ({first_slot_label})…")
        self.root.update_idletasks()

        self._thumb_thread = threading.Thread(
            target=self._run_thumbnail_worker,
            kwargs={
                "gen_id": gen_id,
                "queued_jobs": queued_jobs,
                "initial_warnings": initial_warnings,
                "show_dialogs": show_dialogs,
            },
            daemon=True,
        )
        self._thumb_thread.start()
        self.root.after(15, self._poll_thumbnail_queue)

    def _run_thumbnail_worker(
        self,
        *,
        gen_id: int,
        queued_jobs: list[tuple[int, Path, int, int]],
        initial_warnings: list[str],
        show_dialogs: bool,
    ) -> None:
        total = len(queued_jobs)
        for idx, (slot, chosen_path, box_w, box_h) in enumerate(queued_jobs, start=1):
            if gen_id != self._thumb_generation_id:
                return
            try:
                preview_img, info_summary = load_ui_preview_thumbnail(chosen_path, box_w, box_h)
            except Exception as exc:
                self._thumb_queue.put(
                    ("slot_error", gen_id, idx, total, slot, chosen_path, str(exc))
                )
                continue

            if gen_id != self._thumb_generation_id:
                return
            self._thumb_queue.put(
                ("slot_ready", gen_id, idx, total, slot, chosen_path, preview_img, info_summary)
            )

        if gen_id == self._thumb_generation_id:
            self._thumb_queue.put(("batch_done", gen_id, total, initial_warnings, show_dialogs))

    def _poll_thumbnail_queue(self) -> None:
        if not self._is_loading_thumbnails:
            return

        # Pop at most ONE current-generation item per UI tick so each thumbnail paints progressively
        msg: tuple[object, ...] | None = None
        while True:
            try:
                candidate = self._thumb_queue.get_nowait()
            except queue.Empty:
                break
            if candidate[1] == self._thumb_generation_id:
                msg = candidate
                break

        if msg is None:
            self.root.after(20, self._poll_thumbnail_queue)
            return

        kind = msg[0]
        if kind == "slot_ready":
            _, _gen_id, idx, total, slot, chosen_path, preview_img, info_summary = msg
            slot_int = int(slot)  # type: ignore[arg-type]
            idx_int = int(idx)  # type: ignore[arg-type]
            total_int = int(total)  # type: ignore[arg-type]
            path_obj: Path = chosen_path  # type: ignore[assignment]
            pil_img: Image.Image = preview_img  # type: ignore[assignment]

            self.slot_paths[slot_int] = path_obj
            self._thumb_loaded_in_batch += 1
            self.cards[slot_int].show_image(path_obj, pil_img, str(info_summary))
            self._update_slot_summary()
            self.progressbar.configure(value=float(idx_int))
            self.status_var.set(
                f"Loaded thumbnail {idx_int}/{total_int} ({SLOT_ENGLISH_LABELS[slot_int]})…"
            )
            self.root.update_idletasks()
            self.root.after(15, self._poll_thumbnail_queue)

        elif kind == "slot_error":
            _, _gen_id, idx, _total, slot, chosen_path, err_text = msg
            slot_int = int(slot)  # type: ignore[arg-type]
            idx_int = int(idx)  # type: ignore[arg-type]
            path_obj = chosen_path  # type: ignore[assignment]
            self._thumb_preview_errors.append(f"{path_obj.name}: {err_text}")

            if slot_int in self.slot_paths:
                prev_name = SlotThumbnailCard._truncate_filename(self.slot_paths[slot_int].name)
                self.cards[slot_int].file_label.configure(
                    text=prev_name, style="SlotFileLoaded.TLabel"
                )
            else:
                self.cards[slot_int].show_empty()

            self.progressbar.configure(value=float(idx_int))
            self.root.update_idletasks()
            self.root.after(15, self._poll_thumbnail_queue)

        elif kind == "batch_done":
            _, _gen_id, _total, initial_warnings, show_dialogs = msg
            self._is_loading_thumbnails = False
            if not self._is_generating:
                self.load_btn.configure(state="normal")
                self.create_pdfs_btn.configure(state="normal")

            if self._thumb_loaded_in_batch > 0:
                self.status_var.set(
                    f"Loaded {self._thumb_loaded_in_batch} slot(s) — "
                    f"{len(self.slot_paths)} of 13 total ready."
                )
            else:
                self.status_var.set("No valid image previews loaded.")

            all_warnings = list(initial_warnings)  # type: ignore[arg-type]
            if self._thumb_preview_errors:
                all_warnings.append(
                    "Could not read image preview:\n  • "
                    + "\n  • ".join(self._thumb_preview_errors)
                )
            if all_warnings and bool(show_dialogs):
                messagebox.showwarning(
                    "Image Slot Assignment Warning",
                    "\n\n".join(all_warnings),
                    parent=self.root,
                )

    def on_clear_images(self) -> None:
        if self._is_generating:
            return
        # Cancel any in-flight progressive thumbnail load immediately
        self._thumb_generation_id += 1
        if self._is_loading_thumbnails:
            self._is_loading_thumbnails = False
            self.load_btn.configure(state="normal")
            self.create_pdfs_btn.configure(state="normal")

        self.slot_paths.clear()
        for card in self.cards.values():
            card.show_empty()
        self._update_slot_summary()
        self.progressbar.configure(value=0.0)
        self.status_var.set("Cleared all image slots.")

    def on_show_help(self) -> None:
        """Open (or focus) the formatted Help pop-up dialog."""
        if self._help_window is not None and self._help_window.winfo_exists():
            self._help_window.deiconify()
            self._help_window.lift()
            self._help_window.focus_force()
            return

        win = tk.Toplevel(self.root)
        win.title(f"{APP_TITLE} — Help")
        win.configure(background="#F1F5F9")
        win.transient(self.root)
        if self._icon_images:
            try:
                win.iconphoto(False, *self._icon_images)
            except Exception:
                pass

        dlg_w = self._px(680)
        dlg_h = self._px(580)
        win.minsize(self._px(480), self._px(380))

        self.root.update_idletasks()
        root_x = self.root.winfo_rootx()
        root_y = self.root.winfo_rooty()
        root_w = self.root.winfo_width()
        root_h = self.root.winfo_height()
        pos_x = max(20, root_x + (root_w - dlg_w) // 2)
        pos_y = max(20, root_y + (root_h - dlg_h) // 2)
        win.geometry(f"{dlg_w}x{dlg_h}+{pos_x}+{pos_y}")

        pad = self._px(14)
        outer = ttk.Frame(win, padding=(pad, pad, pad, pad), style="App.TFrame")
        outer.pack(fill=tk.BOTH, expand=True)

        card = ttk.Frame(outer, padding=(1, 1, 1, 1), style="Card.TFrame")
        card.pack(fill=tk.BOTH, expand=True, pady=(0, self._px(10)))

        text_pad_x = self._px(16)
        text_pad_y = self._px(12)
        text_widget = tk.Text(
            card,
            wrap=tk.WORD,
            background="#FFFFFF",
            foreground="#1E293B",
            relief=tk.FLAT,
            borderwidth=0,
            highlightthickness=0,
            padx=text_pad_x,
            pady=text_pad_y,
            cursor="arrow",
        )
        scrollbar = ttk.Scrollbar(card, orient=tk.VERTICAL, command=text_widget.yview)
        text_widget.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        render_markdown_into_text_widget(text_widget, HELP_MARKDOWN, self.dpi_scale)

        btn_row = ttk.Frame(outer, style="App.TFrame")
        btn_row.pack(fill=tk.X)

        def _close_help(_event: object = None) -> None:
            self._help_window = None
            if win.winfo_exists():
                win.destroy()

        close_btn = ttk.Button(
            btn_row,
            text="Close",
            style="Primary.TButton",
            command=_close_help,
        )
        close_btn.pack(side=tk.RIGHT)

        win.protocol("WM_DELETE_WINDOW", _close_help)
        win.bind("<Escape>", _close_help)
        self._help_window = win
        close_btn.focus_set()

    def on_browse_profile(self) -> None:
        if self._is_generating:
            return

        current_profile = self._get_selected_profile_path()
        if current_profile is not None and current_profile.parent.is_dir():
            init_dir = str(current_profile.parent)
        elif WINDOWS_COLOR_DIR.is_dir():
            init_dir = str(WINDOWS_COLOR_DIR)
        else:
            init_dir = str(Path.cwd())

        chosen = filedialog.askopenfilename(
            parent=self.root,
            title="Select Printer ICC Colour Profile",
            initialdir=init_dir,
            filetypes=[
                ("ICC Colour Profiles", "*.icc *.icm"),
                ("All Files", "*.*"),
            ],
        )
        if not chosen:
            return

        chosen_path = Path(chosen)
        try:
            icc_info = inspect_icc_profile(chosen_path.read_bytes(), chosen_path.stem)
            if icc_info.num_components != 3 or icc_info.color_space_sig != "RGB ":
                raise ValueError(
                    f"Printer Colour Profile '{icc_info.description}' must be a 3-channel RGB ICC "
                    f"profile for 24-bit RGB rasterization and Windows GDI printing "
                    f"(found {icc_info.color_space_sig.strip()!r}, /N={icc_info.num_components})."
                )
        except Exception as exc:
            messagebox.showerror(
                "Invalid ICC Colour Profile",
                f"The selected file is not a valid 3-channel RGB ICC colour profile:\n\n"
                f"{chosen_path}\n\n{exc}",
                parent=self.root,
            )
            return

        self.profile_path_var.set(str(chosen_path))
        self._profile_tooltip.text = f"{chosen_path}\nProfile: {icc_info.description} (/N={icc_info.num_components})"
        self.status_var.set(f"Selected OutputIntent profile: {icc_info.description}")

    def on_browse_ghostscript(self) -> None:
        if self._is_generating:
            return

        current_gs = self._get_selected_ghostscript_path()
        gs_root = Path(r"C:\Program Files\gs")
        prog_files = Path(r"C:\Program Files")
        if current_gs is not None and current_gs.parent.is_dir():
            init_dir = str(current_gs.parent)
        elif GHOSTSCRIPT_PATH.parent.is_dir():
            init_dir = str(GHOSTSCRIPT_PATH.parent)
        elif gs_root.is_dir():
            init_dir = str(gs_root)
        elif prog_files.is_dir():
            init_dir = str(prog_files)
        else:
            init_dir = str(Path.cwd())

        chosen = filedialog.askopenfilename(
            parent=self.root,
            title="Select Ghostscript Console Executable (e.g. gswin64c.exe)",
            initialdir=init_dir,
            filetypes=[
                ("Windows Executable", "*.exe"),
                ("All Files", "*.*"),
            ],
        )
        if not chosen:
            return

        chosen_path = Path(chosen)
        self.ghostscript_path_var.set(str(chosen_path))
        self._ghostscript_tooltip.text = str(chosen_path)
        self.status_var.set(f"Selected Ghostscript executable: {chosen_path.name}")

    # --------------------------------------------------------------------------
    # Background Thread PDF/X-4 Generation, Ghostscript Rasterization & GDI Print
    # --------------------------------------------------------------------------

    def _set_controls_enabled(self, enabled: bool) -> None:
        btn_state = "normal" if enabled else "disabled"
        combo_state = "readonly" if enabled else "disabled"

        self.load_btn.configure(state=btn_state)
        self.clear_btn.configure(state=btn_state)
        self.browse_profile_btn.configure(state=btn_state)
        self.browse_ghostscript_btn.configure(state=btn_state)
        self.bpc_checkbutton.configure(state=btn_state)
        self.create_pdfs_btn.configure(state=btn_state)

        self.country_combo.configure(state=combo_state)
        self.layout_combo.configure(state=combo_state)
        self.rendering_intent_combo.configure(state=combo_state)
        if self._has_printers:
            self.printer_combo.configure(state=combo_state)
            self.printer_settings_btn.configure(state=btn_state)
        else:
            self.printer_combo.configure(state="disabled")
            self.printer_settings_btn.configure(state="disabled")

    def on_create_pdfs(self) -> None:
        if self._is_generating or self._is_loading_thumbnails:
            return

        if not self.slot_paths:
            messagebox.showwarning(
                "No Images Loaded",
                "Please load at least one calendar image (month01..month13) before creating PDFs, rasterizing, and printing.",
                parent=self.root,
            )
            return

        if REQUIRE_ALL_13_SLOTS and len(self.slot_paths) < 13:
            missing = [f"{s:02d} ({SLOT_ENGLISH_LABELS[s]})" for s in range(1, 14) if s not in self.slot_paths]
            messagebox.showwarning(
                "Missing Calendar Slots",
                "All 13 slots are required before creating PDFs, rasterizing, and printing.\n\nMissing:\n  • "
                + "\n  • ".join(missing),
                parent=self.root,
            )
            return

        printer_name = self._get_selected_printer_name()
        if printer_name is None:
            messagebox.showwarning(
                "Printer Required",
                "Please select a Printer before creating PDFs, rasterizing, and printing.",
                parent=self.root,
            )
            return

        profile_path = self._get_selected_profile_path()
        if profile_path is None:
            messagebox.showwarning(
                "Printer Colour Profile Required",
                "Please select a Printer Colour Profile (.icc / .icm) before creating PDFs, rasterizing, and printing.",
                parent=self.root,
            )
            return

        ghostscript_path = self._get_selected_ghostscript_path()
        if ghostscript_path is None:
            messagebox.showwarning(
                "Ghostscript Path Required",
                "Please select a Ghostscript executable (e.g. gswin64c.exe) before creating PDFs, rasterizing, and printing.",
                parent=self.root,
            )
            return

        location = self.country_var.get()
        layout_name = self.layout_var.get()
        image_rendering_intent = self.image_rendering_intent_var.get()
        black_point_compensation = bool(self.black_point_compensation_var.get())
        self.calendar_year = determine_target_calendar_year()
        self.year_display_var.set(str(self.calendar_year))

        try:
            if not ghostscript_path.is_file():
                raise FileNotFoundError(
                    f"Selected Ghostscript executable does not exist on disk: {ghostscript_path}"
                )
            layout_spec = resolve_calendar_layout(layout_name)
            resolve_image_rendering_intent(image_rendering_intent)
            srgb_icc, output_icc = validate_environment_and_profiles(
                output_profile_path=profile_path,
                location=location,
                calendar_year=self.calendar_year,
                layout_spec=layout_spec,
            )
            font_sizing = register_font_and_compute_sizing(layout_spec.text_target_height_mm)
        except Exception as exc:
            messagebox.showerror(
                "Configuration Preflight Error",
                str(exc),
                parent=self.root,
            )
            return

        if self._persist_config_on_close:
            self.save_current_config()

        saved_printer_entry = self._printer_settings.get(printer_name)
        saved_devmode_bytes = (
            saved_printer_entry.decode_devmode_bytes() if saved_printer_entry is not None else None
        )
        ordered_jobs = sorted(self.slot_paths.items(), key=lambda kv: kv[0])

        self._is_generating = True
        self._cancel_event.clear()
        self._set_controls_enabled(False)
        self.progressbar.configure(maximum=float(len(ordered_jobs)), value=0.0)
        self.status_var.set(
            f"Preflight: querying printer capabilities and page fit for '{printer_name}'…"
        )

        self._worker_thread = threading.Thread(
            target=self._run_batch_worker,
            kwargs={
                "jobs": ordered_jobs,
                "calendar_year": self.calendar_year,
                "location": location,
                "layout_spec": layout_spec,
                "srgb_icc": srgb_icc,
                "output_icc": output_icc,
                "font_sizing": font_sizing,
                "ghostscript_path": ghostscript_path,
                "printer_name": printer_name,
                "saved_devmode_bytes": saved_devmode_bytes,
                "image_rendering_intent": image_rendering_intent,
                "black_point_compensation": black_point_compensation,
            },
            daemon=True,
        )
        self._worker_thread.start()
        self.root.after(40, self._poll_worker_queue)

    def _run_batch_worker(
        self,
        *,
        jobs: list[tuple[int, Path]],
        calendar_year: int,
        location: str,
        layout_spec: CalendarLayoutSpec,
        srgb_icc: ICCProfileInfo,
        output_icc: ICCProfileInfo,
        font_sizing: FontSizing,
        ghostscript_path: Path,
        printer_name: str,
        saved_devmode_bytes: bytes | None,
        image_rendering_intent: str,
        black_point_compensation: bool,
    ) -> None:
        total = len(jobs)
        completed: list[GeneratedSheetResult] = []
        batch_output_dirs: dict[Path, Path] = {}

        def _resolve_batch_output_dir(source_parent: Path) -> Path:
            with _CALENDAR_LOG_LOCK:
                key = source_parent.resolve()
                if key not in batch_output_dirs:
                    batch_output_dirs[key] = create_unique_temp_output_dir(source_parent)
                return batch_output_dirs[key]

        unique_source_parents: list[Path] = []
        seen_parents: set[Path] = set()
        for _slot, img_path in jobs:
            resolved_parent = img_path.parent.resolve()
            if resolved_parent not in seen_parents:
                seen_parents.add(resolved_parent)
                unique_source_parents.append(resolved_parent)

        def _resolve_batch_log_paths() -> list[Path]:
            return [
                _resolve_batch_output_dir(src_parent) / CALENDAR_LOG_FILENAME
                for src_parent in unique_source_parents
            ]

        CALENDAR_LOG_HANDLER.bind_batch_resolver(_resolve_batch_log_paths)
        try:
            # Preflight: validate DEVMODE, query GDI page metrics, and verify page fit BEFORE creating PDFs
            page_metrics, validated_devmode_bytes, refreshed_printer_settings = (
                query_printer_page_metrics_and_settings(
                    printer_name=printer_name,
                    saved_devmode_bytes=saved_devmode_bytes,
                )
            )
            printer_dpi = page_metrics.dpi
            self._worker_queue.put((
                "printer_settings_queried",
                printer_name,
                refreshed_printer_settings,
            ))

            expected_tiff_w_px = round(layout_spec.page_width_mm / 25.4 * printer_dpi.xdpi)
            expected_tiff_h_px = round(layout_spec.page_height_mm / 25.4 * printer_dpi.ydpi)
            check_image_fits_printer_page(
                page_metrics,
                expected_tiff_w_px,
                expected_tiff_h_px,
                printer_name=printer_name,
                context_label="Preflight check: Calendar sheet",
            )

            for idx, (slot, image_path) in enumerate(jobs, start=1):
                if self._cancel_event.is_set():
                    self._worker_queue.put(("cancelled", completed))
                    return

                slot_en = SLOT_ENGLISH_LABELS[slot]
                pdf_status = f"Creating PDF for {slot_en} {calendar_year} ({idx}/{total})…"
                self._worker_queue.put(("progress", float(idx - 1), pdf_status))

                pdf_result = generate_calendar_sheet_pdf(
                    slot=slot,
                    source_image_path=image_path,
                    output_dir_resolver=_resolve_batch_output_dir,
                    calendar_year=calendar_year,
                    location=location,
                    srgb_icc=srgb_icc,
                    output_icc=output_icc,
                    font_sizing=font_sizing,
                    image_rendering_intent=image_rendering_intent,
                    layout_spec=layout_spec,
                )

                def _report_gs_stage(
                    stage: str,
                    *,
                    _idx: int = idx,
                    _slot_en: str = slot_en,
                ) -> None:
                    if stage == "diagnosis":
                        self._worker_queue.put((
                            "progress",
                            float(_idx - 1) + 0.15,
                            f"Diagnosing PDF for {_slot_en} {calendar_year} ({_idx}/{total})…",
                        ))
                    elif stage == "rasterize":
                        self._worker_queue.put((
                            "progress",
                            float(_idx - 1) + 0.30,
                            (
                                f"Rasterizing {_slot_en} {calendar_year} at "
                                f"{printer_dpi.display_label} ({_idx}/{total})…"
                            ),
                        ))

                tiff_path, log_path = diagnose_and_rasterize_pdf_with_ghostscript(
                    ghostscript_path=ghostscript_path,
                    pdf_path=pdf_result.output_pdf_path,
                    resolution_dpi=printer_dpi,
                    black_point_compensation=black_point_compensation,
                    cancel_event=self._cancel_event,
                    on_stage=_report_gs_stage,
                )

                self._worker_queue.put((
                    "progress",
                    float(idx - 1) + 0.70,
                    f"Printing {slot_en} {calendar_year} to '{printer_name}' ({idx}/{total})…",
                ))

                print_res = print_tiff_to_windows_printer(
                    printer_name=printer_name,
                    devmode_bytes=validated_devmode_bytes,
                    tiff_path=tiff_path,
                    calendar_year=calendar_year,
                    log_path=log_path,
                    cancel_event=self._cancel_event,
                )

                completed_result = replace(
                    pdf_result,
                    output_tiff_path=tiff_path,
                    calendar_log_path=log_path,
                    print_result=print_res,
                )
                completed.append(completed_result)
                self._worker_queue.put((
                    "progress",
                    float(idx),
                    f"Printed {slot_en} {calendar_year} (job #{print_res.job_id}, {idx}/{total}).",
                ))

            append_batch_completion_summary_to_logs(
                results=completed,
                calendar_year=calendar_year,
                output_profile_desc=output_icc.description,
                printer_dpi=printer_dpi,
                printer_name=printer_name,
            )
            self._worker_queue.put(("done", completed, output_icc.description, printer_dpi))
        except (GhostscriptCancelledError, PrintCancelledError):
            self._worker_queue.put(("cancelled", completed))
        except PrinterPageFitError as exc:
            LOGGER.warning("Printer page-fit check failed: %s", exc)
            self._worker_queue.put(("page_fit_error", str(exc), completed))
        except Exception as exc:
            LOGGER.error("Batch PDF/X-4 generation, rasterization, and printing failed: %s", exc)
            self._worker_queue.put(("error", str(exc), completed))
        finally:
            CALENDAR_LOG_HANDLER.unbind_batch_resolver()

    def _poll_worker_queue(self) -> None:
        finished = False
        while True:
            try:
                msg = self._worker_queue.get_nowait()
            except queue.Empty:
                break

            kind = msg[0]
            if kind == "printer_settings_queried":
                q_printer_name = str(msg[1])
                q_settings: PrinterDriverSettings = msg[2]  # type: ignore[assignment]
                if q_printer_name not in self._printer_settings:
                    self._printer_settings[q_printer_name] = q_settings
                    self._refresh_printer_settings_summary()
                    if self._persist_config_on_close:
                        self.save_current_config()

            elif kind == "progress":
                completed_val, status_text = msg[1], msg[2]
                self.progressbar.configure(value=float(completed_val))
                self.status_var.set(str(status_text))

            elif kind == "done":
                results: list[GeneratedSheetResult] = msg[1]  # type: ignore[assignment]
                printer_dpi: PrinterDpi = msg[3]  # type: ignore[assignment]
                self._finish_generation_state()
                self.progressbar.configure(value=float(len(results)))
                self.status_var.set(
                    f"Completed & printed {len(results)} sheet(s) ({printer_dpi.display_label}) — "
                    f"summary written to {CALENDAR_LOG_FILENAME}."
                )
                finished = True

            elif kind == "cancelled":
                partial: list[GeneratedSheetResult] = msg[1]  # type: ignore[assignment]
                self._finish_generation_state()
                self.status_var.set(f"Cancelled after {len(partial)} sheet(s).")
                finished = True

            elif kind == "page_fit_error":
                fit_err_text = str(msg[1])
                partial_results: list[GeneratedSheetResult] = msg[2]  # type: ignore[assignment]
                self._finish_generation_state()
                self.status_var.set(
                    f"Aborted — sheet does not fit the selected printer page size (see {CALENDAR_LOG_FILENAME})."
                )
                prefix = (
                    f"Completed and printed {len(partial_results)} sheet(s) before abort.\n\n"
                    if partial_results
                    else ""
                )
                messagebox.showwarning(
                    "Page Size Does Not Fit",
                    f"{prefix}{fit_err_text}",
                    parent=self.root,
                )
                finished = True

            elif kind == "error":
                err_text = str(msg[1])
                partial_results = msg[2]  # type: ignore[assignment]
                self._finish_generation_state()
                self.status_var.set(
                    f"PDF creation / rasterization / printing aborted due to an error (see {CALENDAR_LOG_FILENAME})."
                )
                prefix = (
                    f"Completed {len(partial_results)} sheet(s) before error.\n\n"
                    if partial_results
                    else ""
                )
                messagebox.showerror(
                    "PDF/X-4, Rasterization & Printing Error",
                    f"{prefix}{err_text}",
                    parent=self.root,
                )
                finished = True

        if self._is_generating and not finished:
            self.root.after(40, self._poll_worker_queue)

    def _finish_generation_state(self) -> None:
        self._is_generating = False
        self._set_controls_enabled(True)

    def _on_close_requested(self) -> None:
        self._thumb_generation_id += 1
        self._is_loading_thumbnails = False
        if self._is_generating:
            confirm = messagebox.askyesno(
                "Operation in Progress",
                "PDF generation / Ghostscript rasterization / printing is still running.\n\n"
                "Stop and close Photo Calendar?",
                parent=self.root,
            )
            if not confirm:
                return
            self._cancel_event.set()
            if self._worker_thread is not None and self._worker_thread.is_alive():
                self._worker_thread.join(timeout=3.0)
        if self._persist_config_on_close:
            self.save_current_config()
        CALENDAR_LOG_HANDLER.flush_pending_to_existing_recent_logs()
        self.root.destroy()


# ==============================================================================
# Application Entry Point
# ==============================================================================

def main() -> int:
    configure_silent_calendar_logging()
    configure_windows_high_dpi_and_appid()
    root = tk.Tk()

    def _handle_tk_callback_exception(
        exc_type: type[BaseException],
        exc_value: BaseException,
        exc_traceback: TracebackType | None,
    ) -> None:
        tb_text = "".join(
            traceback.format_exception(exc_type, exc_value, exc_traceback)
        ).rstrip()
        LOGGER.error("Unhandled UI callback error:\n%s", tb_text)

    root.report_callback_exception = _handle_tk_callback_exception  # type: ignore[method-assign]
    if "--smoke-test" in sys.argv[1:]:
        root.withdraw()
        PhotoCalendarApp(root, persist_config_on_close=False)
        root.update()
        root.after(60, root.destroy)
    else:
        PhotoCalendarApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
