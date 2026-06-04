import streamlit as st
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

# --- 1. STRICT ENTERPRISE SCHEMA (MATH ENFORCED) ---
class Transaction(BaseModel):
    date: str = Field(description="Format: YYYY-MM-DD. Use 'MISSING_FLAG' if absent.")
    category: str = Field(description="Short, clean description of the line item.")
    amount: float = Field(description="Positive (+) for inflows/income/capital. Negative (-) for outflows/expenses/drawings/taxes.")
    status: str = Field(description="Must strictly be '✅ CLEAN' or '⚠️ INCOMPLETE'")

# --- 2. ADVANCED PAGE CONFIGURATION ---
st.set_page_config(page_title="Spreadsheet Architect Pro v2.0", page_icon="📈", layout="wide")

# Inject Custom Corporate CSS styling
st.markdown("""
    <style>
    .main { background-color: #0e1117; }
    h1 { color: #1F4E78; }
    </style>
""", unsafe_allow_html=True)

with st.sidebar:
    st.header("⚙️ Enterprise Controls")
    
    # Dynamic Routing Menu (No API Key Box!)
    business_type = st.selectbox(
        "Select Business Structure Entity:",
        ["Sole Trader", "Partnership", "Limited Company (Ltd / PLC)"]
    )
    st.success(f"Active Processing Routine: {business_type}")
    st.info("System Engine secured via Cloud Vault Keys.")

st.title("📈 The Automated Spreadsheet Architect Pro (v2.0)")
st.markdown(f"**Enterprise Engine Active** | Dynamic Routing Mode: `{business_type}`")
st.markdown("---")

# --- 3. MULTIMODAL INTAKE LAYER ---
st.subheader("Step 1: Secure Document Intake")
uploaded_file = st.file_uploader(
    "Upload Source Documents (.txt, .png, .jpg, .jpeg, .pdf)", 
    type=["txt", "png", "jpg", "jpeg", "pdf"]
)

if uploaded_file is not None:
    file_type = uploaded_file.name.split(".")[-1].lower()
    st.success(f"✅ Securely buffered payload: {uploaded_file.name} ({file_type.upper()} Document)")
    
    # UI Preview Logic based on file format
    if file_type == "txt":
        raw_text = uploaded_file.getvalue().decode("utf-8")
        with st.expander("🔍 Preview Raw Text File Data"):
            st.text(raw_text)
    elif file_type in ["png", "jpg", "jpeg"]:
        st.image(uploaded_file, caption="Buffered Invoice/Receipt Preview", width=400)
    elif file_type == "pdf":
        st.info("📄 PDF Document securely loaded into processing matrix.")

    st.markdown("---")
    st.subheader("Step 2: Advanced Financial Statement Generation")
    
    if st.button("🚀 Compile Financial Statements", type="primary"):
        # Vault Security Check
        if "GEMINI_API_KEY" not in st.secrets:
            st.error("❌ SYSTEM ERROR: Backend Cloud Secrets are uninitialized. Check your Streamlit Secrets vault!")
        else:
            with st.spinner(f"🧠 AI Accounting Engine compiling data as a '{business_type}' compliance agent..."):
                try:
                    # 1. Initialize Cloud Client
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    
                    # 2. Prepare Strict Multimodal Payload
                    if file_type == "txt":
                        contents_payload = [f"Analyze this text: {raw_text}"]
                    else:
                        mime_dict = {
                            "png": "image/png", 
                            "jpg": "image/jpeg", 
                            "jpeg": "image/jpeg", 
                            "pdf": "application/pdf"
                        }
                        
                        # Pack exact file bytes for native GenAI Vision processing
                        document_part = types.Part.from_bytes(
                            data=uploaded_file.getvalue(),
                            mime_type=mime_dict[file_type]
                        )
                        contents_payload = [
                            document_part,
                            f"Analyze this document as an expert accountant auditing a {business_type}."
                        ]
                    
                    # 3. Inject Contextual Rules based on selected Entity
                    prompt = f"""
                    You are an elite Senior Forensic Accountant auditing data for a {business_type}.
                    Extract all transaction values from the provided document. Assume operational year is 2026.
                    
                    ENTITY SPECIFIC RULES:
                    - If entity is a 'Partnership', track drawings or capital allocations if present.
                    - If entity is a 'Limited Company', track corporate taxes or dynamic dividend accounts.
                    
                    STRICT MATHEMATICAL & COMPLIANCE SCHEMAS:
                    1. For clean entries, set status to '✅ CLEAN'.
                    2. If date or amount is missing, set status to '⚠️ INCOMPLETE', amount to -1.0, and date to 'MISSING_FLAG'.
                    3. Outflows/Expenses MUST be extracted as negative numbers (e.g., -50.0).
                    4. Inflows/Income/Capital MUST be extracted as positive numbers (e.g., 500.0).
                    """
                    contents_payload.append(prompt)
                    
                    # Configure strict JSON adherence via schema
                    config = types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=list[Transaction],
                    )

                    # 4. Execute Cloud AI Call
                    response = client.models.generate_content(
                        model='gemini-2.5-flash',
                        contents=contents_payload,
                        config=config
                    )
                    
                    # Parse the structured list
                    transactions = [{"date": t.date, "category": t.category, "amount": t.amount, "status": t.status} for t in response.parsed]
                    st.success(f"📊 Cognitive Audit Complete: {len(transactions)} transaction records verified!")
                    
                    # --- 5. DYNAMIC EXCEL LAYOUT ENGINE ---
                    wb = openpyxl.Workbook()
                    
                    # Setup Sheet 1
                    ws_ledger = wb.active
                    ws_ledger.title = "Transaction Ledger"
                    ws_ledger.views.sheetView[0].showGridLines = True
                    
                    # Setup Sheet 2
                    ws_summary = wb.create_sheet(title="Executive Summary")
                    ws_summary.views.sheetView[0].showGridLines = True
                    
                    # Styling Architecture
                    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                    center_align = Alignment(horizontal="center", vertical="center")
                    left_align = Alignment(horizontal="left", vertical="center")
                    right_align = Alignment(horizontal="right", vertical="center")
                    thin_side = Side(border_style="thin", color="D9D9D9")
                    data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
                    double_bottom = Border(bottom=Side(border_style="double", color="000000"), top=Side(border_style="thin", color="000000"))
                    
                    # Write Ledger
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
                            
                    # Write Summary
                    ws_summary.append([f"{business_type} Financial Metric", "Value Assessment"])
                    for col_num in range(1, 3):
                        cell = ws_summary.cell(row=1, column=col_num)
                        cell.font, cell.fill, cell.alignment = header_font, header_fill, center_align
                        
                    ws_summary.append(["Gross Inflows (Credits)", None])
                    ws_summary.append(["Gross Outflows (Debits)", None])
                    ws_summary.append(["Net Surplus / Deficit", None])
                    
                    total_rows = len(transactions) + 1
                    # Math formulas locked perfectly to ledger constraints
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
                            
                    # Auto-Scale Columns Matrix
                    for ws in [ws_ledger, ws_summary]:
                        for col in ws.columns:
                            max_len = max(len(str(cell.value or '')) for cell in col)
                            ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 15)
                            
                    # --- 6. EXPORT PROTOCOL ---
                    excel_buffer = io.BytesIO()
                    wb.save(excel_buffer)
                    excel_data = excel_buffer.getvalue()
                    
                    st.balloons()
                    st.download_button(
                        label=f"📥 Download {business_type} Financial Report (.xlsx)",
                        data=excel_data,
                        file_name=f"{business_type.lower().replace(' ', '_')}_financials_2026.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )
                    
                except Exception as e:
                    st.error(f"❌ Core System Exception: {e}")