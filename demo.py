from pathlib import Path

from io import BytesIO
from zipfile import BadZipFile, ZipFile

import streamlit as st
from openpyxl import Workbook

from app import build_download_table, create_zip
from archive_inspector import inspect_zip
from bulk_files import MAX_FILES, MAX_TOTAL, OFFICIAL_HOSTS, bundle, download_official_pdf, extract
import requests

SAMPLES = {
    "https://example.com/math-paper.txt": b"Practice question: Find the sum of the first five positive integers.\n",
    "https://example.com/math-solution.txt": b"Solution: 1 + 2 + 3 + 4 + 5 = 15.\n",
    "https://example.com/physics-paper.txt": b"Practice question: How far does an object travel at 3 m/s in 4 s?\n",
}


def workbook_bytes():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Practice resources"
    sheet.append(["Subject", "Title", "Year", "Question Paper URL", "Solution URL"])
    sheet.append(["Mathematics", "Number Practice", 2026, *list(SAMPLES)[:2]])
    sheet.append(["Physics", "Motion Practice", 2026, list(SAMPLES)[2]])
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def archive_inspector():
    st.title("Archive Inspector")
    st.write("Review the contents listed in a ZIP and calculate its SHA-256 fingerprint. The inspector reads the file directory and never extracts its contents.")
    st.link_button("Open the workbook downloader", "?tool=downloader")
    upload = st.file_uploader("ZIP file, up to 5 MB", type=["zip"], max_upload_size=5)
    if upload is None:
        return

    try:
        report = inspect_zip(upload.getvalue())
    except (BadZipFile, ValueError) as error:
        st.error("This file is not a readable ZIP archive." if isinstance(error, BadZipFile) else str(error))
        return
    st.metric("Files in archive", len(report["files"]))
    st.code(report["sha256"], language=None)
    if report["files"]:
        st.dataframe(report["files"], hide_index=True, width="stretch")


def bulk_download():
    st.subheader("Bulk download")
    st.write("Drop multiple files to package them together, or add a workbook containing official PDF links.")
    uploads = st.file_uploader("Drop files here", accept_multiple_files=True, key="bundle_files")
    workbook = st.file_uploader("Optional workbook of PDF links", type=["xlsx"], key="bundle_workbook")
    st.caption("Up to 100 files and 32 MB. Workbook downloads support " + ", ".join(sorted(OFFICIAL_HOSTS)) + ".")
    ready = bool(uploads or workbook)
    if ready:
        st.caption(f"Ready to package: {len(uploads)} uploaded files" + (" plus workbook" if workbook else ""))
    if st.button("Prepare bulk download", type="primary", disabled=not ready):
        st.session_state.pop("bulk_result", None)
        try:
            total = sum(item.size for item in uploads) + (workbook.size if workbook else 0)
            if total > MAX_TOTAL or len(uploads) > MAX_FILES:
                raise ValueError("Reduce the batch to 100 files and 32 MB.")
            files = [(upload.name, upload.getvalue()) for upload in uploads]
            failures = []
            if workbook:
                with ZipFile(BytesIO(workbook.getvalue())) as book:
                    entries = book.infolist()
                    if len(entries) > 200 or sum(entry.file_size for entry in entries) > MAX_TOTAL:
                        raise ValueError("The workbook expands beyond the allowed size.")
                records, _ = build_download_table(workbook.getvalue(), workbook.name)
                urls = unique_urls(records)
                if len(urls) > 5:
                    raise ValueError("Use up to five workbook URLs per batch.")
                if not urls:
                    failures.append("No PDF links were detected in the workbook.")
                total = sum(len(payload) for _, payload in files)
                for url in urls:
                    try:
                        name, payload = download_official_pdf(url, MAX_TOTAL - total)
                        files.append((name, payload))
                        total += len(payload)
                    except (ValueError, requests.RequestException) as error:
                        failures.append(str(error))
            st.session_state.bulk_result = (bundle(files) if files else None, len(files), failures)
        except (OSError, ValueError, BadZipFile) as error:
            st.error(str(error))
    if "bulk_result" in st.session_state:
        archive, count, failures = st.session_state.bulk_result
        for issue in failures:
            st.warning(issue)
        if archive:
            label = "Download file package" if count == 1 else f"Download {count} files together"
            st.download_button(label, archive, "bulk-download.zip", "application/zip")
        else:
            st.info("Add files or an approved workbook to prepare a download.")


def unique_urls(records):
    if records.empty:
        return []
    return list(dict.fromkeys(records["URL"]))


def unzip_files():
    st.subheader("Extract ZIP files")
    st.write("Drop one or more ZIPs to unpack their files in one step. Download files individually or as one combined archive.")
    uploads = st.file_uploader("Drop ZIP files here", type=["zip"], accept_multiple_files=True, key="extract_files")
    if uploads:
        st.caption(f"ZIP files ready to extract: {len(uploads)}")
    if st.button("Extract ZIP files", type="primary", disabled=not uploads):
        st.session_state.pop("extracted_result", None)
        try:
            if len(uploads) > 10 or sum(item.size for item in uploads) > MAX_TOTAL:
                raise ValueError("Use up to ten ZIP files and 32 MB per batch.")
            if not uploads:
                raise ValueError("Drop a ZIP file first.")
            files = extract([(item.name, item.getvalue()) for item in uploads])
            st.session_state.extracted_result = (files, bundle(files))
        except (ValueError, BadZipFile, OSError, NotImplementedError, RuntimeError) as error:
            st.error(f"Could not extract the batch. {error}")
    if "extracted_result" in st.session_state:
        files, archive = st.session_state.extracted_result
        if not files:
            st.info("The selected ZIPs have no files.")
            return
        st.download_button("Download all extracted files", archive, "extracted-files.zip", "application/zip")
        with st.expander(f"Download individual files ({len(files)})"):
            for index, (name, payload) in enumerate(files):
                st.download_button(name, payload, name.rsplit("/", 1)[-1], key=f"extracted-{index}")


def main():
    st.set_page_config(page_title="Olympiad Bulk Downloader", layout="wide")
    stylesheet = Path(__file__).with_name("portfolio.css").read_text()
    st.markdown(f"<style>{stylesheet}</style>", unsafe_allow_html=True)
    if st.query_params.get("tool") == "archive-inspector":
        archive_inspector()
        return
    st.markdown('<section class="pf-hero"><div><strong>Olympiad Bulk Downloader</strong><h1>Package files or unpack ZIPs</h1><p>Drop your files to download a batch, or extract several ZIP archives at once.</p></div><span class="pf-art archive" aria-hidden="true"></span></section>', unsafe_allow_html=True)
    bulk, unzip, sample = st.tabs(["Bulk download", "Extract ZIPs", "Sample workbook"])
    with bulk:
        bulk_download()
    with unzip:
        unzip_files()
    with sample:
        sample_workbook()


def sample_workbook():
    st.caption("The sample packages bundled practice files and makes no network requests.")
    st.link_button("Open Archive Inspector", "?tool=archive-inspector")
    workbook = workbook_bytes()
    table, _ = build_download_table(workbook, "practice.xlsx")
    subjects = sorted(table["Subject / Category"].unique())
    controls, preview = st.columns([1, 2], gap="large")
    with controls:
        with st.container(border=True):
            st.subheader("Archive options")
            st.download_button("Download sample workbook", workbook, "practice.xlsx")
            selected = st.multiselect("Subjects", subjects, default=subjects)
            filtered = table[table["Subject / Category"].isin(selected)]
            if filtered.empty:
                st.info("Choose a subject to build your archive.")
            else:
                records = [
                    {
                        **row,
                        "Status": "Success",
                        "Filename": row["URL"].rsplit("/", 1)[-1],
                        "Content": SAMPLES[row["URL"]],
                        "Content Type": "text/plain",
                        "Error": "",
                    }
                    for row in filtered.to_dict("records")
                ]
                st.download_button(
                    "Download organized ZIP", create_zip(records),
                    "practice-files.zip", "application/zip", type="primary",
                )
    with preview:
        st.subheader("Archive preview")
        st.dataframe(filtered[["Subject / Category", "Title / Source", "File Type", "URL"]], hide_index=True)


if __name__ == "__main__":
    main()
