# Olympiad Bulk Downloader

A local Streamlit app that organizes Olympiad question-paper and solution links from Excel workbooks into a downloadable ZIP.

## How it works

1. Upload an Excel workbook with URL or hyperlink cells. For example, use one sheet per subject and include columns such as **Exam**, **Year**, **Question Paper URL**, and **Solution URL**.
2. Review the detected links and filter by subject, exam, or file type.
3. Download the selected files and an Excel report. Optionally merge PDFs or extract their text.

## Run locally

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
streamlit run app.py
```

The app fetches links from uploaded workbooks. Use trusted workbooks and material you have permission to download.
