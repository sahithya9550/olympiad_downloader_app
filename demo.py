from io import BytesIO

import streamlit as st
from openpyxl import Workbook

from app import build_download_table, create_zip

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


def main():
    st.set_page_config(page_title="Olympiad Bulk Downloader", layout="wide")
    st.title("Olympiad Bulk Downloader")
    st.write("Inspect links in a sample workbook, filter by subject, and download an organized ZIP.")
    st.caption("This demo packages bundled practice files. It makes no requests to workbook URLs.")
    workbook = workbook_bytes()
    st.download_button("Download sample workbook", workbook, "practice.xlsx")
    table, _ = build_download_table(workbook, "practice.xlsx")
    subjects = sorted(table["Subject / Category"].unique())
    selected = st.multiselect("Subjects", subjects, default=subjects)
    filtered = table[table["Subject / Category"].isin(selected)]
    st.dataframe(filtered, hide_index=True)
    if filtered.empty:
        st.info("Choose a subject to build your archive.")
        return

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
    st.download_button("Download organized ZIP", create_zip(records), "practice-files.zip", "application/zip")


if __name__ == "__main__":
    main()
