# Photo Calendar

A single-file Windows 11 High-DPI desktop application for generating strictly color-managed **PDF/X-4:2010 (ISO 15930-7)** photo calendar sheets (`January`–`December` plus a `Cover` sheet) from tagged RGB **JPEG** and **8-bit / 16-bit TIFF** photographs.

## Features

- **Strict PDF/X-4:2010 & ICC Color Management:**
  - Preserves each input photograph's embedded 3-channel RGB ICC profile (e.g., Adobe RGB 1998, ProPhoto RGB, sRGB) with `/Perceptual` rendering intent.
  - Paints the semi-transparent bottom overlay bar (`/ca 0.5`) and exact-millimeter `Calibri` typography in `/ICCBased` sRGB with `/RelativeColorimetric` intent—zero bare `DeviceRGB`, `DeviceGray`, or `DeviceCMYK` operators.
  - Defines an explicit Page `/Group` (`/S /Transparency`, `/CS [/ICCBased sRGB]`, `/I true`), embeds the selected printer ICC profile in `/Catalog /OutputIntents` (`/S /GTS_PDFX`), and writes synchronized Document Info (`/Trapped /False`) and uncompressed UTF-8 XMP metadata.
  - Runs a built-in 6-point `pikepdf` PDF/X-4 + SHA-256 bit-exact payload self-audit in memory before writing each `.pdf`.
- **Lossless Image Embedding (No Resampling or Re-Encoding):**
  - **JPEG (`.jpg`, `.jpeg`):** Embeds raw DCT stream bytes directly (`/Filter /DCTDecode`, `/BitsPerComponent 8`).
  - **TIFF (`.tif`, `.tiff`):** Embeds unconverted 8-bit (`uint8`) or 16-bit big-endian (`>u2`) interleaved RGB pixels (`/Filter /FlateDecode`, `/BitsPerComponent 8` or `16`) and extracts ICC profiles from TIFF tag `34675` (`InterColorProfile`).
- **Exact-Millimeter Typography & Bavarian Holidays:**
  - Positions every month and day token by exact glyph advance widths and millimeter gaps (no space characters, no font auto-shrinking), highlighting Sundays and Bavarian fixed/movable bank holidays.
  - Cover sheet (`month13`) centers the 4-digit target calendar year inside the bottom overlay bar.
- **Windows 11 High-DPI Tkinter GUI:**
  - Per-Monitor v2 DPI scaling, embedded SVG application icon (`resvg-py`), progressive background-decoded 13-slot `3:2` thumbnail grid, Windows printer discovery (`pywin32`), and threaded non-blocking PDF generation.

## Requirements

- **OS:** Windows 11 (64-bit)
- **Runtime:** [uv](https://docs.astral.sh/uv/) (manages Python 3.12+ and all PEP 723 inline script dependencies automatically)

## Quick Start

```powershell
uv run calendar_page.py
```

1. Click **Load Images…** and select JPEG or TIFF files whose filenames include `month01`..`month13`, `month_01`..`month_13`, or `month-01`..`month-13` (`01`–`12` = January–December, `13` = Cover).
2. Verify or browse for your **Printer Colour Profile** (`.icc` / `.icm`).
3. Click **Create PDFs**. Each generated and audited PDF/X-4 sheet is saved alongside its source image as `<source_image_stem>.pdf`.

## License

Released under the [MIT License](LICENSE).
