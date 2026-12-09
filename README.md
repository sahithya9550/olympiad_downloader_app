<div align="center">

# Olympiad Bulk Downloader

**Bundle uploaded files, collect approved exam PDFs, and unpack ZIPs in one workspace.**

<img alt="Python" src="https://img.shields.io/badge/Python-1d4ed8">
<img alt="Streamlit" src="https://img.shields.io/badge/Streamlit-0f766e">
<img alt="OpenPyXL" src="https://img.shields.io/badge/OpenPyXL-334155">
<img alt="Pandas" src="https://img.shields.io/badge/Pandas-5b21b6">

[Open live demo](https://sahithya-olympiad-downloader.onrender.com/) · [Try the workflow](#try-the-workflow) · [Architecture](#architecture) · [Quick start](#quick-start)

</div>

![Olympiad Bulk Downloader showing the separate bulk and ZIP-extraction tabs](docs/demo.webp)

## Upload and download workflows

| Workflow | What to do |
| --- | --- |
| Bulk download | Drop multiple files and download one batch archive. Optionally upload an Excel workbook with up to five direct PDFs from approved JEE/NTA websites. |
| Extract ZIPs | Drop one or more ZIPs. Unpack the batch, then download individual files or one combined archive. |
| Sample workbook | Explore the preloaded materials and see how the archive is organized. |

Processing has a 100-file, 32 MB limit. Extraction preserves relative paths and rejects unsafe archive entries. Workbook PDF requests reject redirects and unapproved hosts.


## Try the workflow

[Archive Inspector](https://sahithya-olympiad-downloader.onrender.com/?tool=archive-inspector) is a companion utility. It lists file paths and sizes and calculates a SHA-256 fingerprint without extracting the ZIP.

1. Open the demo and download the sample workbook if you want to see its structure.
2. Select **Mathematics**, **Physics**, or both.
3. Download the organized ZIP and open its Excel report.

The hosted demo uses bundled sample files. The local tool also supports workbook uploads, HTTP downloads, PDF merging, and PDF text extraction for files you have permission to use.

![Archive Inspector showing the file inventory and fingerprint of a sample ZIP](docs/archive-inspector.webp)

## Architecture

```mermaid
flowchart TD
    A["Read workbook sheets and hyperlinks"] --> B["Extract and classify file links"]
    B --> C["Filter subjects and file types"]
    C --> D["Collect the selected files"]
    D --> E["Export a ZIP and Excel report"]
```

## Quick start

From a checkout of this repository, run:

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
streamlit run app.py
```

Use `streamlit run demo.py` to run the hosted walkthrough locally. For the full local app, use workbooks from trusted sources.

## Project structure

| Path | Purpose |
| --- | --- |
| [app.py](app.py) | Workbook parsing, filters, download processing, and ZIP output |
| [demo.py](demo.py) | Hosted walkthrough using bundled samples |
| [requirements.txt](requirements.txt) | Python dependencies |
