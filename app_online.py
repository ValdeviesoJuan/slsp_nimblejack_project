import streamlit as st
import pandas as pd
from PIL import Image
from datetime import datetime 
from google import genai
import gspread
from oauth2client.service_account import ServiceAccountCredentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
import time
import requests
import json
import re
import io

from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request 

# --- 1. PROFESSIONAL PAGE CONFIG ---
st.set_page_config(
    page_title="NimbleJack Receipt Scanners", 
    layout="centered"
)

# --- 2. WHITE-LABEL CSS ---
hide_streamlit_style = """
            <style>
            #MainMenu {visibility: hidden;}
            footer {visibility: hidden;}
            header {visibility: hidden;}
            .stDeployButton {display:none;}
            /* Keep dataframe toolbar visible (no hover required) */
            [data-testid="stElementToolbar"] {
                opacity: 1 !important;
                visibility: visible !important;
            }
            /* Give the main content/table more horizontal room */
            .block-container {
                max-width: 1400px;
                padding-left: 2rem;
                padding-right: 2rem;
            }
            </style>
            """
st.markdown(hide_streamlit_style, unsafe_allow_html=True)

# --- CONFIGURATION VARIABLES ---
# ⚠️ REPLACE WITH YOUR ADMIN SHEET ID
MASTER_ADMIN_SHEET_ID = "155k3ftu83CyOBwMLaxP0JwghOVSrRtCGOmcpn8hF-sA"

# --- SECRETS SETUP ---
GOOGLE_API_KEY: str = ""
SHEETS_CREDS: dict[str, object] = {}

try:
    if "GOOGLE_API_KEY" in st.secrets:
        GOOGLE_API_KEY = str(st.secrets["GOOGLE_API_KEY"])
    else:
        st.error("System Error: Missing API Key.")
        st.stop()

    if "gcp_service_account" in st.secrets:
        SHEETS_CREDS = dict(st.secrets["gcp_service_account"])
        private_key = SHEETS_CREDS.get("private_key")
        if isinstance(private_key, str):
            SHEETS_CREDS["private_key"] = private_key.replace("\\n", "\n")
    else:
        st.error("System Error: Missing Credential Configuration.")
        st.stop()
except Exception as e:
    st.error(f"Configuration Error: {e}")
    st.stop()

# The new google-genai SDK uses a client instance instead of global configuration.
genai_client = genai.Client(api_key=GOOGLE_API_KEY)

# --- BACKEND FUNCTIONS ---

@st.cache_resource
def get_google_sheet_client():
    scopes = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = ServiceAccountCredentials.from_json_keyfile_dict(
        SHEETS_CREDS, scopes=scopes  # type: ignore[arg-type]  # oauth2client accepts list[str] at runtime
    )
    return gspread.authorize(creds)

@st.cache_data(ttl=600)
def fetch_sheet_data(sheet_id):
    try:
        client = get_google_sheet_client()
        sheet = client.open_by_key(sheet_id).sheet1
        return sheet.get_all_values()
    except:
        return None

@st.cache_data
def convert_df_to_excel(df):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Transactions')
    return buffer.getvalue()

def get_drive_service():
    oauth = st.secrets["gcp_oauth"]
    creds = Credentials(
        None,
        refresh_token=oauth["refresh_token"],
        token_uri="https://oauth2.googleapis.com/token",
        client_id=oauth["client_id"],
        client_secret=oauth["client_secret"],
        scopes=["https://www.googleapis.com/auth/drive"],
    )
    if not creds.valid:
        creds.refresh(Request())
    return build("drive", "v3", credentials=creds)

# NEW UPLOAD FUNCTION USING OAUTH2
def upload_to_drive(image_file, filename, folder_id):
    try:
        if not folder_id or folder_id == "N/A" or folder_id == "":
            return "No Drive Folder Configured"

        service = get_drive_service()
        file_metadata = {"name": filename, "parents": [folder_id]}
        image_file.seek(0)
        media = MediaIoBaseUpload(image_file, mimetype=image_file.type)
        file = service.files().create(
            body=file_metadata, media_body=media, fields="id, webViewLink"
        ).execute()
        return file.get("webViewLink")
    except Exception as e:
        return f"Upload Error: {e}"

# PREVIOUS IMPLEMENTATION (COMMENTED OUT)
# def upload_to_drive(image_file, filename, folder_id):
#     try:
#         if not folder_id or folder_id == "N/A" or folder_id == "":
#             return "No Drive Folder Configured"
        
#         creds = ServiceAccountCredentials.from_json_keyfile_dict(SHEETS_CREDS, ["https://www.googleapis.com/auth/drive"])
#         service = build('drive', 'v3', credentials=creds)
        
#         file_metadata = {'name': filename, 'parents': [folder_id]}
#         image_file.seek(0)
#         media = MediaIoBaseUpload(image_file, mimetype=image_file.type)
        
#         file = service.files().create(body=file_metadata, media_body=media, fields='id, webViewLink').execute()
#         return file.get('webViewLink')
#     except Exception as e:
#         return f"Upload Error: {e}"

def check_login(username, password):
    try:
        client = get_google_sheet_client()
        sh = client.open_by_key(MASTER_ADMIN_SHEET_ID).sheet1
        users = sh.get_all_records()
        current_date = datetime.now().date()
        
        for user in users:
            if str(user['Username']).strip() == str(username).strip() and str(user['Password']).strip() == str(password).strip():
                try:
                    end_date_str = str(user['End_Date']).strip()
                    sub_end_date = datetime.strptime(end_date_str, "%Y-%m-%d").date()
                    if current_date > sub_end_date:
                        return None, None, "❌ Subscription Expired."
                    
                    sheet_id = user.get('Sheet_ID')
                    folder_id = user.get('Folder_ID') or user.get('Folder ID') or user.get('folder_id') or ""
                    return sheet_id, folder_id, "Success"
                except:
                    sheet_id = user.get('Sheet_ID')
                    folder_id = user.get('Folder_ID') or user.get('Folder ID') or user.get('folder_id') or ""
                    return sheet_id, folder_id, "Success (Date Warning)"
        return None, None, "❌ Access Denied."
    except Exception as e:
        return None, None, "System Error"

def clean_currency(value):
    try:
        clean = re.sub(r'[^\d.-]', '', str(value))
        return float(clean)
    except:
        return 0.0

def clean_invoice(value):
    return re.sub(r'[\W_]+', '', str(value).lower())

def check_duplicate(raw_data, new_invoice, new_total=None):
    """Return True when the invoice number already exists in the sheet.

    Duplicate detection is based on invoice number only (normalized), because the
    same receipt scanned again should be blocked even if parsed totals differ slightly.
    """
    try:
        if not raw_data or len(raw_data) <= 1:
            return False

        target_inv = clean_invoice(new_invoice)

        # Ignore missing/unclear invoice numbers (can't reliably dedupe them).
        if not target_inv or target_inv in {"na", "n/a", "unclear", "none", "null", "unknown", "N/A", "Unclear"}:
            return False

        for row in raw_data[1:]:
            if len(row) > 5:
                old_inv = clean_invoice(row[8])
                if old_inv and old_inv == target_inv:
                    return True
        return False
    except Exception:
        return False

def delete_row_by_invoice(sheet, row_number, invoice_to_delete, current_user, inv_col=6):
    try:
        # Verify the target row before deleting to avoid removing the wrong transaction
        # when invoice numbers are duplicated or the sheet has changed.
        row_values = sheet.row_values(row_number)
        if len(row_values) < 2:
            return False, "❌ Error: Selected transaction no longer exists. Please refresh."

        row_user = str(row_values[1]).strip() if len(row_values) > 1 else ""
        row_invoice = row_values[inv_col - 1] if len(row_values) >= inv_col else ""

        if row_user != str(current_user).strip():
            return False, "❌ Error: Permission denied for the selected transaction."

        if clean_invoice(row_invoice) != clean_invoice(invoice_to_delete):
            return False, "❌ Error: The sheet changed since it was loaded. Please refresh and try again."

        sheet.delete_rows(row_number)
        return True, "✅ Transaction deleted."
    except Exception as e:
        return False, f"❌ System Error: {str(e)}"

# --- FRONTEND ---
if 'logged_in' not in st.session_state:
    st.session_state['logged_in'] = False

if not st.session_state['logged_in']:
    st.markdown("## NimbleJack Receipt Scanner")
    with st.form("login_form"):
        user = st.text_input("Username", type="default")
        pw = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login")
        if submitted:
            sid, fid, msg = check_login(user, pw)
            if sid:
                st.session_state.update({'logged_in': True, 'sheet_id': sid, 'folder_id': fid, 'user': user})
                st.rerun()
            else:
                st.error(msg)
    st.stop() 

# DASHBOARD
st.sidebar.text(f"User: {st.session_state['user']}")
if st.sidebar.button("Sign Out"):
    st.session_state['logged_in'] = False
    st.rerun()

st.title("NimbleJack Receipt Scanner")

tab1, tab2 = st.tabs(["📸 Scan Receipt", "📜 History & Manage"])

# === TAB 1: SCANNER ===
with tab1:
    st.markdown("### Upload New Transaction") 
    uploaded_file = st.file_uploader("Upload Receipt", type=["jpg", "png", "jpeg"])

    if uploaded_file:
        image = Image.open(uploaded_file)
        file_id = f"{uploaded_file.name}-{uploaded_file.size}-{getattr(uploaded_file, 'last_modified', '')}"

        if st.session_state.get("last_processed_file_id") != file_id:
            st.session_state["last_processed_file_id"] = file_id
            st.session_state["last_processed_result"] = None

        process_clicked = st.button("Process Document", type="primary")
        status = st.container()

        stored_result = st.session_state.get("last_processed_result")
        if stored_result and stored_result.get("file_id") == file_id and not process_clicked:
            with status:
                kind = stored_result.get("kind")
                message = stored_result.get("message", "")
                if kind == "success":
                    st.success(message)
                elif kind == "duplicate":
                    st.error(message)
                elif kind == "error":
                    st.error(message)
                data = stored_result.get("data")
                if data:
                    c1, c2, c3 = st.columns(3)
                    c1.metric("Merchant", data.get("merchant", "N/A"))
                    c2.metric("Date", data.get("date", "N/A"))
                    c3.metric("Invoice #", data.get("invoice_num", "N/A"))
                    f1, f2, f3 = st.columns(3)
                    f1.metric("Net", f"{data.get('net_amt', '0.00')}")
                    f2.metric("VAT", f"{data.get('vat_amt', '0.00')}")
                    f3.metric("TOTAL", f"{data.get('currency', '')} {data.get('total', '0.00')}".strip())

        st.image(image, width=300)

        if process_clicked:
            with status:
                with st.spinner("⚡ NimbleJack AI is processing..."):
                    
                    # --- NEW GENERATION MODEL LIST ---
                    # Based on the user's explicit Google AI Studio API permissions
                    model_list = [
                       "gemini-3.5-flash-lite",
                       'gemini-2.5-flash',
                       'gemini-2.0-flash',
                       'gemini-flash-latest'
                    ]
                    
                    ai_response_text = None
                    error_logs = []

                    for model_name in model_list:
                        try:
                            prompt = """
                            Extract these exact keys in JSON format: "invoice_date" (when the invoice was issued/taken, usually it's in line with the time. Also when extracting the date, it must be strictly YYYY-MM-DD), "merchant", "tax_type", "tin", "currency", "invoice_type", "invoice_number", "total_amount", "net_amount", "vat_amount".
                            Do not include Markdown. Only return the JSON object.
                            If Net/VAT are missing, calculate them (Net = Total / 1.12).
                            For the tax_type key, examples of its values are "VAT", "Non-VAT", if you can't find it, return "N/A".
                            For the invoice_type key, examples of its values are "Sales Invoice", "Official Receipt", "Cash Invoice", "Service Invoice", "Acknowledgement Receipt", etc. If you can't find it, return "N/A".
                            If any key is unclear, return "Unclear" for that key.
                            If any key is missing or can't be found, return "N/A" for that key.
                            """
                            response = genai_client.models.generate_content(
                                model=model_name,
                                contents=[prompt, image],
                            )
                            ai_response_text = response.text
                            break 
                        except Exception as e:
                            # Save the error for this specific model so we don't just see the last one
                            error_logs.append(f"{model_name}: {str(e)}")
                            time.sleep(1)
                            continue
                    
                    if ai_response_text is None:
                        detailed_errors = " | ".join(error_logs)
                        st.session_state["last_processed_result"] = {
                            "file_id": file_id,
                            "kind": "error",
                            "message": f"System Busy. Error Details: {detailed_errors}",
                        }
                        st.rerun()

                    # --- SMART JSON PARSER ---
                    try:
                        match = re.search(r'\{.*\}', ai_response_text, re.DOTALL)
                        if match:
                            clean_text = match.group(0)
                            data = json.loads(clean_text)
                        else:
                            raise ValueError("No JSON found")
                        
                        date = data.get("date", "N/A")
                        invoice_date = data.get("invoice_date", "N/A")
                        merchant = data.get("merchant", "N/A")
                        tax_type = data.get("tax_type", "N/A")
                        tin = data.get("tin", "N/A")
                        currency = data.get("currency", "N/A")
                        invoice_type = data.get("invoice_type", "N/A")
                        invoice_num = data.get("invoice_number", "N/A")
                        total = data.get("total_amount", "0.00")
                        net_amt = data.get("net_amount", "0.00")
                        vat_amt = data.get("vat_amount", "0.00")
                    except Exception as e:
                        st.session_state["last_processed_result"] = {
                            "file_id": file_id,
                            "kind": "error",
                            "message": f"Error parsing receipt data. (Raw AI: {ai_response_text[:50]}...)",
                        }
                        st.rerun()

                    c1, c2, c3 = st.columns(3)
                    c1.metric("Merchant", merchant)
                    c2.metric("Date", date)
                    c3.metric("Invoice #", invoice_num)
                    f1, f2, f3 = st.columns(3)
                    f1.metric("Net", f"{net_amt}")
                    f2.metric("VAT", f"{vat_amt}")
                    f3.metric("TOTAL", f"{total}")
                    
                    try:
                        client = get_google_sheet_client()
                        sheet = client.open_by_key(st.session_state['sheet_id']).sheet1
                        
                        # Fetch cached data matrix for in-memory duplicate check
                        raw_data = fetch_sheet_data(st.session_state['sheet_id'])
                        
                        result_data = {
                            "merchant": merchant,
                            "date": date,
                            "invoice_num": invoice_num,
                            "net_amt": net_amt,
                            "vat_amt": vat_amt,
                            "total": total,
                            "currency": currency,
                        }

                        if check_duplicate(raw_data, invoice_num, total):
                            st.session_state["last_processed_result"] = {
                                "file_id": file_id,
                                "kind": "duplicate",
                                "message": f"? Duplicate Blocked: Invoice '{invoice_num}' exists.",
                                "data": result_data,
                            }
                            st.rerun()
                        else:
                            clean_merch = re.sub(r'[\W_]+', '_', str(merchant)).strip('_')
                            clean_inv = re.sub(r'[\W_]+', '_', str(invoice_num)).strip('_')
                            fname = f"{date}_{clean_merch}_{clean_inv}.jpg".replace("/", "-").replace(" ", "_")
                            
                            folder_id = st.session_state.get('folder_id', '')
                            img_link = upload_to_drive(uploaded_file, fname, folder_id)
                            
                            row_data = [
                                str(datetime.now()), 
                                st.session_state['user'], 
                                invoice_date,
                                merchant, 
                                tax_type,
                                tin, 
                                currency,
                                invoice_type,
                                invoice_num, 
                                total,
                                net_amt, 
                                vat_amt, 
                                img_link
                            ]
                            sheet.append_row(row_data)
                            
                            # Apply Auto-Sort chronologically by Invoice Date (Column 5/E, ascending)
                            try:
                                # Get the actual bound of the data so we only sort rows with data
                                last_data_row = len(sheet.col_values(1))
                                if last_data_row > 1:
                                    # Range A2 to Z (to include all future possible columns), up to last_data_row
                                    sheet.sort((5, 'asc'), range=f'A2:Z{last_data_row}')
                            except Exception as e:
                                # Failing to sort shouldn't block the user from proceeding
                                print(f"Auto-sort warning: {e}")
                            
                            # Clear cache to force next reload to fetch updated sheet content
                            st.cache_data.clear()
                            
                            st.session_state["last_processed_result"] = {
                                "file_id": file_id,
                                "kind": "success",
                                "message": "Saved & Chronologically Sorted!",
                                "data": result_data,
                            }
                            st.rerun()
                    except Exception as e:
                        st.session_state["last_processed_result"] = {
                            "file_id": file_id,
                            "kind": "error",
                            "message": f"Save Failed: {e}",
                        }
                        st.rerun()
                        
with tab2:
    st.markdown("### Transaction History")
    try:
        raw_data = fetch_sheet_data(st.session_state['sheet_id'])
        
        if raw_data and len(raw_data) > 1:
            headers = [h.strip() for h in raw_data[0]]
            rows = raw_data[1:]
            df = pd.DataFrame(rows, columns=headers)
            
            user_col_name = None
            for col in df.columns:
                if col.lower() == 'user':
                    user_col_name = col
                    break
            
            if user_col_name:
                user_df = df[df[user_col_name] == st.session_state['user']]
                
                if not user_df.empty:
                    # Provide an immediate download button above the dataframe
                    # Use Excel export via cached BytesIO to prevent openpyxl performance and memory issues
                    excel_data = convert_df_to_excel(user_df)
                    
                    st.download_button(
                        label="📥 Download as Excel (.xlsx)",
                        data=excel_data,
                        file_name=f"nimblejack_receipts_{st.session_state['user']}.xlsx",
                        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    )

                    # Display-only formatting: show Date_Created time as 12-hour with AM/PM
                    display_df = user_df.copy()
                    for col in display_df.columns:
                        if "date_created" in col.lower().replace(" ", "_") or col.lower() in ("timestamp", "date created"):
                            def _format_date_created(value):
                                dt = pd.to_datetime(value, errors="coerce")
                                if pd.isna(dt):
                                    return value
                                return dt.strftime("%Y-%m-%d %I:%M:%S %p")

                            display_df[col] = display_df[col].apply(_format_date_created)
                            break

                    st.dataframe(display_df, use_container_width=True)
                
                    st.divider()
                    
                    st.subheader("🗑️ Delete Transaction")
                    inv_col_name = None
                    for col in user_df.columns:
                        col_lower = col.lower()
                        # Avoid matching 'Invoice Date' as the Invoice ID column
                        if ('invoice number' in col_lower or 'invoice_number' in col_lower) and 'date' not in col_lower:
                            inv_col_name = col  
                            break
                    
                    if inv_col_name:
                        # Helper to display a rich option in the selectbox
                        def format_transaction(idx):
                            row = user_df.loc[idx]
                            inv = row[inv_col_name]
                            
                            # Try to find Merchant and Date columns gracefully
                            merch_col = next((c for c in user_df.columns if 'merchant' in c.lower()), None)
                            date_col = next((c for c in user_df.columns if 'invoice date' in c.lower() and c != inv_col_name), None)
                            
                            merch_str = f"{row[merch_col]}" if merch_col else ""
                            date_str = f"{row[date_col]}" if date_col else ""
                            
                            return f"INVOICE: {date_str} | {merch_str} | INVOICE NUMBER: {inv}"
 
                        # Use DataFrame index for the selectbox to handle duplicate invoices, but looking nice!
                        options = user_df.index.tolist()
                        selected_idx = st.selectbox("Select Transaction to Delete:", options, format_func=format_transaction)
                        invoice_to_delete = user_df.loc[selected_idx, inv_col_name]

                        @st.dialog("Confirm delete")
                        def confirm_delete_dialog():
                            st.warning(
                                f"Are you sure you want to delete Invoice '{invoice_to_delete}'? This cannot be undone."
                            )
                            confirm_col, cancel_col = st.columns(2)
                            with confirm_col:
                                if st.button("Yes, delete", type="primary"):
                                    # +1 because gspread is 1-indexed, and df.columns is 0-indexed
                                    inv_col_index = user_df.columns.get_loc(inv_col_name) + 1
                                    # DataFrame index maps to sheet row: header is row 1, first data row is df index 0 => sheet row 2
                                    sheet_row_number = int(selected_idx) + 2
                                    client = get_google_sheet_client()
                                    sheet = client.open_by_key(st.session_state['sheet_id']).sheet1
                                    success, msg = delete_row_by_invoice(
                                        sheet,
                                        sheet_row_number,
                                        invoice_to_delete,
                                        st.session_state['user'],
                                        inv_col=inv_col_index,
                                    )
                                    if success:
                                        # Clear cache to force updated display
                                        st.cache_data.clear()
                                        st.session_state.pop("pending_delete", None)
                                        st.rerun()
                                    else:
                                        st.error(msg)
                            with cancel_col:
                                if st.button("Cancel"):
                                    st.rerun()

                        if st.button("Delete", type="primary"):
                            confirm_delete_dialog()
                    else:
                        st.warning("Cannot find 'Invoice' column.")
                else:
                    st.info("No transactions found for your user.")
            else:
                st.error("Error: Could not find 'User' column in spreadsheet.")
        else:
            st.info("Database is empty.")
            
    except Exception as e:
        st.error(f"History Error: {e}")
