import streamlit as st
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from google import genai
from pydantic import BaseModel, Field

# --- 1. CORE SYSTEM SCHEMA ---
class Transaction(BaseModel):
    date: str
    category: str
    amount: float
    status: str = Field(description="Must be '✅ CLEAN' or '⚠️ INCOMPLETE'")

# --- 2. PAGE UI SETUP ---
st.set_page_config(page_title="Automated Spreadsheet Architect", page_icon="📊", layout="wide")

with st.sidebar:
    st.header("⚙️ System Settings")
    api_key_input = st.text_input("Google Gemini API Key:", type="password")
    st.markdown("---")
    st.info("Logged in locally. Application mapped to localhost.")

st.title("📊 The Automated Spreadsheet Architect")
st.markdown("Transform unstructured receipts, emails, and text directly into corporate Excel ledgers.")
st.markdown("---")

# --- 3. FILE INTAKE LAYER ---
st.subheader("Step 1: Secure Document Upload")
uploaded_file = st.file_uploader("Upload Raw Text File (.txt)", type=["txt"])

if uploaded_file is not None:
    raw_text = uploaded_file.getvalue().decode("utf-8")
    with st.expander("🔍 Preview Raw Document Data"):
        st.text(raw_text)

    st.markdown("---")
    st.subheader("Step 2: Cognitive Processing")
    
    if st.button("🚀 Process & Generate Excel Ledger", type="primary"):
        if not api_key_input:
            st.error("⚠️ SECURITY HALT: Please enter your Google Gemini API key in the sidebar.")
        else:
            with st.spinner("🧠 Cognitive Engine Processing... Please wait."):
                try:
                    # 1. Wake up the Engine
                    client = genai.Client(api_key=api_key_input)
                    
                    prompt = f"""
                    You are an Expert Senior Accountant. Extract the transactions from the text.
                    Assume the current operational year is 2026.
                    STRICT RULES:
                    1. If a transaction is complete, set status to '✅ CLEAN'.
                    2. If a date or amount is missing, set status to '⚠️ INCOMPLETE', amount to -1.0, and date to 'MISSING_FLAG'.
                    Text to parse:
                    {raw_text}
                    """
                    
                    # 2. Extract Data via Gemini
                    response = client.models.generate_content(
                        model='gemini-2.5-flash',
                        contents=prompt,
                        config={'response_mime_type': 'application/json', 'response_schema': list[Transaction]},
                    )
                    
                    transactions = [{"date": t.date, "category": t.category, "amount": t.amount, "status": t.status} for t in response.parsed]
                    st.success(f"✅ Data Extraction Complete: {len(transactions)} records processed!")
                    
                    # 3. Compile Corporate Excel Output
                    st.info("📊 Building Corporate Dashboard...")
                    wb = openpyxl.Workbook()
                    
                    # Sheet 1: Ledger
                    ws_ledger = wb.active
                    ws_ledger.title = "Transaction Ledger"
                    ws_ledger.views.sheetView[0].showGridLines = True
                    
                    # Sheet 2: Summary
                    ws_summary = wb.create_sheet(title="Executive Summary")
                    ws_summary.views.sheetView[0].showGridLines = True
                    
                    # Formatting Rules
                    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                    center_align = Alignment(horizontal="center", vertical="center")
                    left_align = Alignment(horizontal="left", vertical="center")
                    right_align = Alignment(horizontal="right", vertical="center")
                    thin_side = Side(border_style="thin", color="D9D9D9")
                    data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
                    double_bottom = Border(bottom=Side(border_style="double", color="000000"), top=Side(border_style="thin", color="000000"))

                    # Write Ledger Data
                    ws_ledger.append(["Transaction Date", "Accounting Category", "Amount ($)", "Audit Status"])
                    for col_num in range(1, 5):
                        cell = ws_ledger.cell(row=1, column=col_num)
                        cell.font, cell.fill, cell.alignment = header_font, header_fill, center_align

                    for row_idx, t in enumerate(transactions, start=2):
                        ws_ledger.append([t["date"], t["category"].title(), t["amount"], t["status"]])
                        ws_ledger.cell(row=row_idx, column=1).alignment = center_align
                        ws_ledger.cell(row=row_idx, column=2).alignment = left_align
                        amount_cell = ws_ledger.cell(row=row_idx, column=3)
                        amount_cell.alignment, amount_cell.number_format = right_align, '$#,##0.00'
                        ws_ledger.cell(row=row_idx, column=4).alignment = center_align
                        for col_num in range(1, 5):
                            ws_ledger.cell(row=row_idx, column=col_num).border = data_border

                    # Write Summary Data
                    ws_summary.append(["Financial Performance Metric", "Value Assessment"])
                    for col_num in range(1, 3):
                        cell = ws_summary.cell(row=1, column=col_num)
                        cell.font, cell.fill, cell.alignment = header_font, header_fill, center_align

                    ws_summary.append(["Gross Cash Inflows (Clean)", None])
                    ws_summary.append(["Operating Expenses (Clean)", None])
                    ws_summary.append(["Net Operational Cash Flow", None])

                    total_rows = len(transactions) + 1
                    ws_summary.cell(row=2, column=2, value=f"=SUMIF('Transaction Ledger'!C2:C{total_rows}, \">0\")")
                    ws_summary.cell(row=3, column=2, value=f"=SUMIF('Transaction Ledger'!C2:C{total_rows}, \"<0\")")
                    ws_summary.cell(row=4, column=2, value="=B2+B3")

                    for r_idx in range(2, 5):
                        ws_summary.cell(row=r_idx, column=1).font = Font(name="Calibri", size=11, bold=(r_idx==4))
                        v_cell = ws_summary.cell(row=r_idx, column=2)
                        v_cell.font, v_cell.number_format, v_cell.alignment = Font(name="Calibri", size=11, bold=(r_idx==4)), '$#,##0.00', right_align
                        if r_idx == 4:
                            ws_summary.cell(row=r_idx, column=1).border = double_bottom
                            v_cell.border = double_bottom

                    for ws in [ws_ledger, ws_summary]:
                        for col in ws.columns:
                            max_len = max(len(str(cell.value or '')) for cell in col)
                            ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 15)

                    # 4. Generate Cloud Download Buffer
                    excel_buffer = io.BytesIO()
                    wb.save(excel_buffer)
                    excel_data = excel_buffer.getvalue()
                    
                    st.balloons()
                    st.success("🎉 Corporate Excel Ledger compiled successfully! Your file is ready below.")
                    
                    st.download_button(
                        label="📥 Download Financial Report (.xlsx)",
                        data=excel_data,
                        file_name="Financial_Report_2026.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )

                except Exception as e:
                    st.error(f"❌ System Engine Error: {e}")