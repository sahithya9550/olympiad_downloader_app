from pathlib import Path

from io import BytesIO
from zipfile import BadZipFile

import streamlit as st
from openpyxl import Workbook

from app import build_download_table, create_zip
from archive_inspector import inspect_zip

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


def main():
    st.set_page_config(page_title="Olympiad Bulk Downloader", layout="wide")
    stylesheet = Path(__file__).with_name("portfolio.css").read_text()
    st.markdown(f"<style>{stylesheet}</style>", unsafe_allow_html=True)
    if st.query_params.get("tool") == "archive-inspector":
        archive_inspector()
        return
    st.markdown('<section class="pf-hero"><div><strong>Olympiad Bulk Downloader</strong><h1>From workbook to archive</h1><p>Filter sample papers by subject, then download a tidy ZIP with its report.</p></div><span class="pf-art archive" aria-hidden="true"></span></section>', unsafe_allow_html=True)
    st.caption("This demo packages bundled practice files. It makes no requests to workbook URLs.")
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
