import streamlit as st
import pandas as pd
import io
 
st.set_page_config(page_title="Excel Multi-Sheet Comparator", layout="wide")
st.title("📘 Enhanced Excel Comparator with Smart Highlights & Export")
 
# Upload files
file1 = st.file_uploader("Upload First Excel File", type=["xlsx"], key="file1")
file2 = st.file_uploader("Upload Second Excel File", type=["xlsx"], key="file2")
 
# Ignore columns input
ignore_columns_input = st.text_input("🔧 Columns to ignore (comma-separated)", value="")
ignore_columns = [col.strip() for col in ignore_columns_input.split(",") if col.strip()]
 
if file1 and file2:
    try:
        xl1 = pd.ExcelFile(file1)
        xl2 = pd.ExcelFile(file2)
 
        sheets1 = set(xl1.sheet_names)
        sheets2 = set(xl2.sheet_names)
 
        common_sheets = sheets1 & sheets2
        only_in_file1 = sheets1 - sheets2
        only_in_file2 = sheets2 - sheets1
 
        report = []
        differences_data = {}
 
        st.subheader("📄 Sheet Summary")
        col1, col2 = st.columns(2)
        with col1:
            st.write("**Sheets only in File 1:**")
            st.write(list(only_in_file1) or "✅ None")
        with col2:
            st.write("**Sheets only in File 2:**")
            st.write(list(only_in_file2) or "✅ None")
 
        st.markdown("---")
        st.subheader("🔍 Comparing Common Sheets")
 
        for sheet in sorted(common_sheets):
            df1 = xl1.parse(sheet).sort_index(axis=1)
            df2 = xl2.parse(sheet).sort_index(axis=1)
 
            df1.drop(columns=[col for col in ignore_columns if col in df1.columns], errors='ignore', inplace=True)
            df2.drop(columns=[col for col in ignore_columns if col in df2.columns], errors='ignore', inplace=True)
 
            df1 = df1.reindex(sorted(df1.columns), axis=1)
            df2 = df2.reindex(sorted(df2.columns), axis=1)
 
            if df1.equals(df2):
                report.append((sheet, "✅ Identical", "-", "-"))
            else:
                diff_mask = df1.ne(df2)
                diff_rows = diff_mask.any(axis=1)
 
                df1_diff = df1[diff_rows]
                df2_diff = df2[diff_rows]
 
                differences_data[sheet] = {
                    "file1": df1_diff,
                    "file2": df2_diff,
                    "diff_mask": diff_mask[diff_rows]
                }
 
                report.append((sheet, "❌ Different", f"{df1.shape}", f"{df2.shape}"))
 
        df_report = pd.DataFrame(report, columns=["Sheet", "Status", "File 1 Shape", "File 2 Shape"])
        st.subheader("📋 Comparison Report")
        st.dataframe(df_report, use_container_width=True)
 
        if differences_data:
            st.subheader("📑 Sheet Differences (Preview)")
            for sheet, data in differences_data.items():
                st.markdown(f"### ❗ {sheet}")
                col1, col2 = st.columns(2)
                with col1:
                    st.write("**File 1**")
                    st.dataframe(data["file1"])
                with col2:
                    st.write("**File 2**")
                    st.dataframe(data["file2"])
 
            def generate_excel_report(summary_df, differences):
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
                    summary_df.to_excel(writer, index=False, sheet_name="Summary")
 
                    workbook = writer.book
                    red_format = workbook.add_format({"bg_color": "#FFC7CE"})
                    bold_format = workbook.add_format({"bold": True})
 
                    def clean(val):
                        return "" if pd.isna(val) or val in [float("inf"), float("-inf")] else val
 
                    def is_valid(val):
                        return not (pd.isna(val) or val == "" or val in [float("inf"), float("-inf")])
 
                    for sheet, data in differences.items():
                        df1 = data["file1"].reset_index(drop=True)
                        df2 = data["file2"].reset_index(drop=True)
                        mask = data["diff_mask"].reset_index(drop=True)
 
                        combined = pd.concat([df1, df2], axis=1, keys=["File1", "File2"])
                        combined.columns = [f"{grp}_{col}" for grp, col in combined.columns]
                        combined = combined.replace([pd.NA, pd.NaT, float('inf'), float('-inf')], "")
 
                        combined.to_excel(writer, sheet_name=sheet[:31], index=False, startrow=1)
                        worksheet = writer.sheets[sheet[:31]]
                        worksheet.write(0, 0, f"Differences in sheet: {sheet}", bold_format)
 
                        rows, cols = mask.shape
                        for r in range(rows):
                            for c in range(cols):
                                if mask.iloc[r, c]:
                                    val1 = clean(df1.iloc[r, c])
                                    val2 = clean(df2.iloc[r, c])
                                    if is_valid(val1) or is_valid(val2):
                                        worksheet.write(r + 1, c, val1, red_format)
                                        worksheet.write(r + 1, c + cols, val2, red_format)
 
                output.seek(0)
                return output
 
            excel_buffer = generate_excel_report(df_report, differences_data)
 
            st.download_button(
                label="📥 Download Full Excel Report",
                data=excel_buffer,
                file_name="excel_comparison_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.success("✅ No differences found in common sheets!")
 
    except Exception as e:
        st.error(f"❌ An error occurred: {e}")
else:
    st.info("👆 Upload both Excel files to begin comparison.")