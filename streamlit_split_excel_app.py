from io import BytesIO
import os
import zipfile

import streamlit as st
from openpyxl import Workbook, load_workbook


def split_into_four_and_zip_bytes(src_bytes: bytes, src_filename: str):
    if not src_filename.lower().endswith(".xlsx"):
        raise ValueError("Please upload an .xlsx file.")

    base_name = os.path.splitext(os.path.basename(src_filename))[0]

    # ---------- First pass: count data rows + capture header ----------
    wb = load_workbook(BytesIO(src_bytes), read_only=True, data_only=True)
    ws = wb.active

    rows_iter = ws.iter_rows(values_only=True)
    try:
        header = next(rows_iter)
    except StopIteration:
        wb.close()
        raise ValueError("The uploaded workbook appears to be empty.")

    total_rows = 0
    for _ in rows_iter:
        total_rows += 1
    wb.close()

    if total_rows == 0:
        raise ValueError("No data rows found below the header.")

    # Determine sizes for 4 near-equal parts
    base = total_rows // 4
    rem = total_rows % 4
    sizes = [base + (1 if i < rem else 0) for i in range(4)]

    # ---------- Second pass: stream rows and write into 4 files ----------
    wb = load_workbook(BytesIO(src_bytes), read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    next(rows_iter)

    part_idx = 0
    written_in_part = 0
    part_stream = BytesIO()
    cur_wb = Workbook(write_only=True)
    cur_ws = cur_wb.create_sheet("Sheet1")
    cur_ws.append(list(header))

    part_files = []
    processed = 0

    for row in rows_iter:
        if written_in_part >= sizes[part_idx]:
            cur_wb.save(part_stream)
            part_name = f"{base_name}_part{part_idx + 1}.xlsx"
            part_files.append((part_name, part_stream.getvalue()))

            part_idx += 1
            written_in_part = 0
            if part_idx >= 4:
                break

            part_stream = BytesIO()
            cur_wb = Workbook(write_only=True)
            cur_ws = cur_wb.create_sheet("Sheet1")
            cur_ws.append(list(header))

        cur_ws.append(list(row))
        written_in_part += 1
        processed += 1

    if part_idx < 4 and written_in_part > 0:
        cur_wb.save(part_stream)
        part_name = f"{base_name}_part{part_idx + 1}.xlsx"
        part_files.append((part_name, part_stream.getvalue()))

    wb.close()

    zip_name = f"{base_name}_split_4parts.zip"
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zipf:
        for part_name, part_bytes in part_files:
            zipf.writestr(part_name, part_bytes)
    zip_bytes = zip_buffer.getvalue()

    return {
        "zip_name": zip_name,
        "zip_bytes": zip_bytes,
        "part_files": part_files,
        "total_rows": total_rows,
        "sizes": sizes,
        "processed": processed,
    }


def main():
    st.set_page_config(page_title="Split Excel Into 4 Parts", page_icon=":file_folder:")
    st.title("Split Excel Into 4 Parts and ZIP")
    st.write("Upload one `.xlsx` file. The first row is treated as header and kept in each part.")

    uploaded_file = st.file_uploader("Source Excel (.xlsx)", type=["xlsx"])

    if uploaded_file is None:
        return

    if st.button("Split and Generate ZIP", type="primary"):
        try:
            result = split_into_four_and_zip_bytes(uploaded_file.getvalue(), uploaded_file.name)
        except Exception as exc:
            st.error(f"Something went wrong: {exc}")
            return

        st.success("Done.")
        st.write(f"Data rows: `{result['total_rows']}`")
        st.write(f"Split sizes: `{result['sizes']}`")
        st.write(f"Processed rows: `{result['processed']}`")

        st.download_button(
            label=f"Download ZIP ({result['zip_name']})",
            data=result["zip_bytes"],
            file_name=result["zip_name"],
            mime="application/zip",
        )

        st.subheader("Optional: Download Each Part")
        for part_name, part_bytes in result["part_files"]:
            st.download_button(
                label=f"Download {part_name}",
                data=part_bytes,
                file_name=part_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=part_name,
            )


if __name__ == "__main__":
    main()
