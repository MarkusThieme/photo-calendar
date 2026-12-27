# Photo Calendar

A single-file Windows 11 High-DPI desktop application for generating strictly color-managed **PDF/X-4:2010 (ISO 15930-7)** photo calendar sheets (`January`–`December` plus a `Cover` sheet) from tagged RGB **JPEG** and **8-bit / 16-bit TIFF** photographs.

## Features

- **Strict PDF/X-4:2010 & ICC Color Management:**
  - Preserves each input photograph's embedded 3-channel RGB ICC profile (e.g., Adobe RGB 1998, ProPhoto RGB, sRGB) with the user-selected `/RelativeColorimetric` or `/Perceptual` rendering intent.
  - Paints the semi-transparent bottom overlay bar (`/ca 0.5`) and exact-millimeter `Calibri` typography in `/ICCBased` sRGB with `/RelativeColorimetric` intent—zero bare `DeviceRGB`, `DeviceGray`, or `DeviceCMYK` operators.
  - Defines an explicit Page `/Group` (`/S /Transparency`, `/CS [/ICCBased sRGB]`, `/I true`), embeds the selected printer ICC profile in `/Catalog /OutputIntents` (`/S /GTS_PDFX`), and writes synchronized Document Info (`/Trapped /False`) and uncompressed UTF-8 XMP metadata.
  - Runs a built-in 6-point `pikepdf` PDF/X-4 + SHA-256 bit-exact payload self-audit in memory before writing each `.pdf`.
- **Lossless Image Embedding (No Resampling or Re-Encoding):**
  - **JPEG (`.jpg`, `.jpeg`):** Embeds raw DCT stream bytes directly (`/Filter /DCTDecode`, `/BitsPerComponent 8`).
  - **TIFF (`.tif`, `.tiff`):** Embeds unconverted 8-bit (`uint8`) or 16-bit big-endian (`>u2`) interleaved RGB pixels (`/Filter /FlateDecode`, `/BitsPerComponent 8` or `16`) and extracts ICC profiles from TIFF tag `34675` (`InterColorProfile`).
- **Exact-Millimeter Typography & Bavarian Holidays:**
  - Positions every month and day token by exact glyph advance widths and millimeter gaps (no space characters, no font auto-shrinking), highlighting Sundays and Bavarian fixed/movable bank holidays.
  - Cover sheet (`month13`) centers the 4-digit target calendar year inside the bottom overlay bar.
- **Ghostscript PDF Diagnosis & 48-Bit LZW TIFF Rasterization:**
  - Automatically queries the active horizontal and vertical DPI directly from the selected Windows printer's `DEVMODE` / GDI Device Context (configurable via the native driver **Configure Printer** dialog and persisted in `config.json`), runs a Ghostscript diagnostic pass (`-sDEVICE=nullpage -dPDFINFO`), and rasterizes to 48-bit LZW TIFF (`-sDEVICE=tiff48nc -sCompression=lzw -dUsePDFX3Profile=0`) with the user's black point compensation choice (`-dBlackPtComp=1` / `-dBlackPtComp=0`), logging all console output to `ghostscript.log`.
- **Windows 11 High-DPI Tkinter GUI:**
  - Per-Monitor v2 DPI scaling, embedded SVG application icon (`resvg-py`), progressive background-decoded 13-slot `3:2` thumbnail grid, Windows printer discovery and persistent `DEVMODE` driver configuration (`pywin32` / `winspool`), and threaded non-blocking PDF generation & Ghostscript rasterization.

## Requirements

- **OS:** Windows 11 (64-bit)
- **Runtime:** [uv](https://docs.astral.sh/uv/) (manages Python 3.12+ and all PEP 723 inline script dependencies automatically)

## Quick Start

```powershell
uv run calendar_page.py
```

1. Click **Load Images…** and select JPEG or TIFF files whose filenames include `month01`..`month13`, `month_01`..`month_13`, or `month-01`..`month-13` (`01`–`12` = January–December, `13` = Cover).
2. Select your **Printer** (optionally click **Configure Printer** to adjust and persist driver settings such as paper source, media type, and quality/DPI), and verify your **Printer Colour Profile** (`.icc` / `.icm`) and **Ghostscript path** (`gswin64c.exe`).
3. Click **Create PDF Files and Rasterize**. Each batch queries the selected printer's DPI, creates a unique `temp` subfolder (`temp`, `temp (1)`, `temp (2)`, …) inside the source image directory, saves the generated and audited PDF/X-4 sheets (`<source_image_stem>.pdf`), diagnoses and rasterizes each sheet via Ghostscript to `<source_image_stem>.tiff`, and writes all Ghostscript console output to `ghostscript.log`.

## License

Released under the [MIT License](LICENSE).
