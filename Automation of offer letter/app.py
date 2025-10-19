"""
Alpha OBS LLP - Offer Letter Automation System
Fixed version with debugging and letterhead support
Connected to style.py for design management
Now uses OAuth 2.0 for Google Drive uploads (no service account needed!)
"""

import os
import pandas as pd
from google.oauth2.service_account import Credentials as SACredentials
from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from datetime import datetime
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx2pdf import convert

# Import styling configuration
try:
    from style import *
except ImportError:
    print("⚠️ Warning: style.py not found. Using default settings.")
    COMPANY = {'name': 'Alpha OBS LLP', 'gstn': '27ABKFA6790L1ZS',
               'email': 'hr@alphaobs.com', 'phone': '+91 7972424325'}
    LOGO = {'enabled': True, 'file': 'logo.png', 'width': Inches(1.5)}
    FONTS = {'body': {'name': 'Arial', 'size': Pt(11)}}
    SIGNATURE = {'spacing_between': 90}

    def get_margin_settings():
        return {'top': Inches(0.6), 'bottom': Inches(0.6),
                'left': Inches(0.8), 'right': Inches(0.8)}

# ==================== CONFIGURATION ====================

SERVICE_ACCOUNT_FILE = 'service-account-key.json'
OAUTH_CREDENTIALS_FILE = 'oauth_credentials.json'
TOKEN_FILE = 'token.json'

SPREADSHEET_ID = '1jhWCY6NtguKioPVAMU-SZ9bHNEpl5j4_e4pR_XvJ8Yg'
SHEET_NAME = 'Form Responses 1'
OUTPUT_DIR = 'generated_offers'
DRIVE_FOLDER_ID = '1ffhphCKBOfNk4eMaxzv3KOaOznt_w0Ns'

# Scopes
COMBINED_SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets.readonly',
    'https://www.googleapis.com/auth/drive.file'
]

# Company Details
COMPANY_NAME = "Alpha OBS LLP"
COMPANY_GSTN = "27ABKFA6790L1ZS"
COMPANY_EMAIL = "hr@alphaobs.com"
COMPANY_PHONE = "+91 7972424325"

# Letterhead Settings
LETTERHEAD_LOGO = 'logo.png'
USE_LETTERHEAD = True

# Font Settings
FONT_NAME = 'Arial'
FONT_SIZE_BODY = Pt(11)
FONT_SIZE_TITLE = Pt(14)
FONT_SIZE_FOOTER = Pt(9)

# ==================== GOOGLE AUTHENTICATION ====================

def get_sheets_service():
    """Authenticate with Google Sheets using OAuth (same as Drive)"""
    creds = None

    # Load existing token
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, COMBINED_SCOPES)

    # If no valid credentials, get new ones
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists(OAUTH_CREDENTIALS_FILE):
                print(f"❌ Error: '{OAUTH_CREDENTIALS_FILE}' not found!")
                print("📋 Download it from: https://console.cloud.google.com/apis/credentials")
                return None

            flow = InstalledAppFlow.from_client_secrets_file(
                OAUTH_CREDENTIALS_FILE, COMBINED_SCOPES)
            creds = flow.run_local_server(port=0)

        # Save token for next time
        with open(TOKEN_FILE, 'w') as token:
            token.write(creds.to_json())

    try:
        service = build('sheets', 'v4', credentials=creds)
        print("✅ Successfully authenticated with Google Sheets (OAuth)")
        return service
    except Exception as e:
        print(f"❌ Error connecting to Google Sheets: {str(e)}")
        return None


def get_drive_service():
    """Authenticate with Google Drive using OAuth 2.0"""
    creds = None

    # Load existing token
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, COMBINED_SCOPES)

    # If no valid credentials, get new ones
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists(OAUTH_CREDENTIALS_FILE):
                print(f"❌ Error: '{OAUTH_CREDENTIALS_FILE}' not found!")
                print("📋 Download it from: https://console.cloud.google.com/apis/credentials")
                return None

            flow = InstalledAppFlow.from_client_secrets_file(
                OAUTH_CREDENTIALS_FILE, COMBINED_SCOPES)
            creds = flow.run_local_server(port=0)

        # Save token for next time
        with open(TOKEN_FILE, 'w') as token:
            token.write(creds.to_json())

    try:
        service = build('drive', 'v3', credentials=creds)
        print("✅ Successfully authenticated with Google Drive (OAuth)")
        return service
    except Exception as e:
        print(f"❌ Error connecting to Google Drive: {str(e)}")
        return None

# ==================== GOOGLE SHEETS CONNECTION ====================

def read_form_responses(service):
    """Read all form responses from Google Sheet"""
    try:
        sheet = service.spreadsheets()
        result = sheet.values().get(
            spreadsheetId=SPREADSHEET_ID,
            range=f'{SHEET_NAME}!A:L'
        ).execute()

        values = result.get('values', [])

        if not values:
            print("⚠️ No data found in the sheet.")
            return None

        print(f"\n📋 RAW DATA FROM SHEET:")
        print(f"Header Row: {values[0]}")
        print(f"Total rows (including header): {len(values)}")

        df = pd.DataFrame(values[1:], columns=values[0])

        print(f"\n✅ Successfully read {len(df)} responses from Google Sheet")
        print(f"\n📊 COLUMN NAMES DETECTED:")
        for i, col in enumerate(df.columns):
            print(f"   Column {i}: '{col}'")

        return df
    except Exception as e:
        print(f"❌ Error reading Google Sheet: {str(e)}")
        return None


def get_latest_response(df):
    """Get the most recent form submission"""
    if df is None or df.empty:
        print("❌ DataFrame is empty!")
        return None

    latest = df.iloc[-1].to_dict()

    print(f"\n📋 LATEST RESPONSE:")
    print("=" * 60)
    for key, value in latest.items():
        print(f"   {key}: '{value}'")
    print("=" * 60)

    return latest

# ==================== COLUMN NAME MAPPING ====================

def get_value_safe(data, possible_keys, default=''):
    """Safely get value from dict with flexible column matching"""
    cleaned_data = {k.strip(): v for k, v in data.items()}

    for key in possible_keys:
        if key in data and data[key] and str(data[key]).strip():
            return str(data[key]).strip()
        if key in cleaned_data and cleaned_data[key] and str(cleaned_data[key]).strip():
            return str(cleaned_data[key]).strip()

    print(f"⚠️ Warning: Could not find any of {possible_keys}")
    print(f"   Available keys: {list(data.keys())}")
    return default


def extract_candidate_data(form_data):
    """Extract candidate data with flexible column name matching"""
    print("\n🔍 Extracting candidate data...")

    first_name = get_value_safe(form_data, [
        'First Name', 'Employee First Name', 'FirstName', 'first name'
    ])

    last_name = get_value_safe(form_data, [
        'Last Name', 'Employee Last Name', 'LastName', 'last name'
    ])

    email = get_value_safe(form_data, [
        'Candidate Email', 'Email', 'Email Address', 'candidate email'
    ])

    ctc = get_value_safe(form_data, [
        'Annual CTC', 'Annual CTC (INR)', 'CTC', 'Salary', 'annual ctc'
    ])

    role = get_value_safe(form_data, [
        'Role of Candidate', 'Role', 'Position', 'Job Title', 'Designation'
    ])

    reporting_to = get_value_safe(form_data, [
        'Reporting To', 'Reporting Manager', 'Manager', 'reporting to'
    ])

    start_date = get_value_safe(form_data, [
        'Starting Date', 'Start Date', 'Joining Date', 'Date of Joining', 'starting date'
    ])

    deadline = get_value_safe(form_data, [
        'Deadline to Sign Offer by', 'Deadline to Sign Offer', 'Deadline', 'deadline'
    ])

    signing_authority = get_value_safe(form_data, [
        'Signing Authority', 'Signing  Authority ', 'Authorized Signatory', 'Signatory', 'signing authority'
    ])

    extracted = {
        'first_name': first_name,
        'last_name': last_name,
        'email': email,
        'ctc': ctc,
        'role': role,
        'reporting_to': reporting_to,
        'start_date': start_date,
        'deadline': deadline,
        'signing_authority': signing_authority
    }

    print("\n✅ Extracted Data:")
    for key, value in extracted.items():
        status = "✓" if value else "✗ MISSING"
        print(f"   {status} {key}: '{value}'")

    return extracted

# ==================== FORMATTING HELPERS ====================

def format_currency(amount):
    if not amount:
        return "0/-"
    try:
        amount_str = str(amount).replace(',', '').replace('₹', '').strip()
        amount_float = float(amount_str)
        return f"{amount_float:,.0f}/-"
    except:
        return str(amount)


def format_date_dmy(date_str):
    if not date_str:
        return datetime.now().strftime('%d/%m/%Y')
    try:
        for fmt in ['%m/%d/%Y', '%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%Y/%m/%d']:
            try:
                date_obj = datetime.strptime(str(date_str), fmt)
                return date_obj.strftime('%d/%m/%Y')
            except:
                continue
        return str(date_str)
    except:
        return str(date_str)


def set_font(run, font_name=FONT_NAME, font_size=FONT_SIZE_BODY, bold=False):
    run.font.name = font_name
    run.font.size = font_size
    run.bold = bold


def add_line(paragraph):
    p = paragraph._element
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)

# ==================== LETTERHEAD ====================

def add_letterhead(doc):
    if USE_LETTERHEAD and os.path.exists(LETTERHEAD_LOGO):
        header = doc.add_paragraph()
        header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = header.add_run()
        run.add_picture(LETTERHEAD_LOGO, width=Inches(4.5))
        header.space_after = Pt(6)
    else:
        header = doc.add_paragraph()
        header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = header.add_run('ALPHA OBS LLP')
        set_font(run, font_size=Pt(14), bold=True)
        header.space_after = Pt(6)

# ==================== GOOGLE DRIVE UPLOAD ====================

def upload_to_drive(file_path, folder_id, drive_service):
    """Upload generated PDF to Google Drive folder using OAuth"""
    if not drive_service:
        print(f"⚠️ Google Drive service not available. Skipping upload.")
        return False

    try:
        print(f"\n☁️ Uploading to Google Drive...")
        print(f"📁 Folder ID: {folder_id}")
        print(f"📄 File: {os.path.basename(file_path)}")

        file_metadata = {
            "name": os.path.basename(file_path),
            "parents": [folder_id]
        }

        media = MediaFileUpload(file_path, mimetype="application/pdf")

        uploaded_file = drive_service.files().create(
            body=file_metadata,
            media_body=media,
            fields="id, webViewLink"
        ).execute()

        file_id = uploaded_file.get('id')
        file_link = uploaded_file.get('webViewLink')

        print(f"✅ ✅ Successfully uploaded to Google Drive!")
        print(f"   File ID: {file_id}")
        print(f"   View here: {file_link}")
        return True

    except Exception as e:
        error_str = str(e)
        print(f"\n❌ Drive upload failed:")
        print(f"   Error: {error_str}")
        
        if "403" in error_str or "does not have permission" in error_str:
            print(f"\n   ⚠️ Make sure the Google Drive folder is shared with your account")
        
        return False

# ==================== OFFER LETTER GENERATION ====================

def generate_offer_letter(form_data, drive_service):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    data = extract_candidate_data(form_data)

    if not data['first_name'] or not data['last_name']:
        print("\n❌ ERROR: Missing essential data (name)")
        return None

    full_name = f"{data['first_name']} {data['last_name']}".strip()
    ctc_formatted = format_currency(data['ctc'])
    start_date_formatted = format_date_dmy(data['start_date'])
    deadline_formatted = format_date_dmy(data['deadline'])
    current_date = datetime.now().strftime('%d/%m/%Y')

    doc = Document()
    sections = doc.sections
    margins = get_margin_settings()
    for section in sections:
        section.top_margin = margins['top']
        section.bottom_margin = margins['bottom']
        section.left_margin = margins['left']
        section.right_margin = margins['right']

    add_letterhead(doc)

    # Title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('OFFER LETTER')
    set_font(run, font_size=FONT_SIZE_TITLE, bold=True)
    title.space_after = Pt(6)

    # Greeting
    greeting = doc.add_paragraph()
    run = greeting.add_run(f'Dear {full_name},')
    set_font(run)
    greeting.space_after = Pt(4)

    # Body content
    p1 = doc.add_paragraph()
    run = p1.add_run(f'{COMPANY_NAME} is excited to bring you on board as {data["role"]}.')
    set_font(run)
    p1.space_after = Pt(4)

    p2 = doc.add_paragraph()
    run = p2.add_run(
        f"We're just a few formalities away from getting down to work. Please take the time to review our offer. It "
        f"includes important details about your compensation, benefits of your anticipated employment with "
        f"{COMPANY_NAME}."
    )
    set_font(run)
    p2.space_after = Pt(4)

    p3 = doc.add_paragraph()
    run = p3.add_run(
        f"{COMPANY_NAME} is offering a full-time position for you as {data['role']} reporting to {data['reporting_to']} "
        f"starting on {start_date_formatted} on a work from home Model."
    )
    set_font(run)
    p3.space_after = Pt(4)

    p4 = doc.add_paragraph()
    run = p4.add_run(
        f"In this position, {COMPANY_NAME} is offering to start you at a pay rate of {ctc_formatted} salary per year, "
        f"starting from {start_date_formatted}."
    )
    set_font(run)
    p4.space_after = Pt(4)

    p5 = doc.add_paragraph()
    run = p5.add_run(
        f"Please indicate your agreement with these terms and signing this offer letter on or before {deadline_formatted}"
    )
    set_font(run)
    p5.space_after = Pt(8)

    # Signature Section
    sig = doc.add_paragraph()
    run = sig.add_run('Sincerely,')
    set_font(run)
    sig.space_after = Pt(0)

    doc.add_paragraph()  # Space for signature

    sig_line = doc.add_paragraph()
    run_left = sig_line.add_run(data['signing_authority'] or 'Nilesh Rathour')
    set_font(run_left, bold=False)

    try:
        spaces = get_signature_spacing()
    except:
        spaces = 120

    sig_line.add_run(' ' * spaces)
    run_right = sig_line.add_run(full_name)
    set_font(run_right, bold=False)

    sig_line.space_after = Pt(0)

    hr_title = doc.add_paragraph()
    run = hr_title.add_run('HR Head')
    set_font(run)
    hr_title.space_after = Pt(0)

    date_para = doc.add_paragraph()
    run = date_para.add_run(current_date)
    set_font(run)
    date_para.space_after = Pt(12)

    # Terms and Conditions
    terms_header = doc.add_paragraph()
    run = terms_header.add_run('Terms and Conditions:')
    set_font(run, bold=True)
    terms_header.space_after = Pt(4)

    term1 = doc.add_paragraph()
    run = term1.add_run(
        '1. It is to be noted that this is a legal document and your signature confirms your acceptance of '
        'the position.'
    )
    set_font(run)
    term1.space_after = Pt(3)

    term2 = doc.add_paragraph()
    run = term2.add_run(
        f'2. If you decide to decline this offer after accepting, for joining any other company, {COMPANY_NAME} '
        f'will have the right to exercise legal action against you and/or your employer.'
    )
    set_font(run)
    term2.space_after = Pt(3)

    term3 = doc.add_paragraph()
    run = term3.add_run(
        '3. You will also need to provide previous 3-month salary slips and relieving letter at the time of '
        'your joining, if applicable.'
    )
    set_font(run)
    term3.space_after = Pt(6)

    # Footer
    footer_line = doc.add_paragraph()
    add_line(footer_line)

    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run(f'{COMPANY_NAME} GSTN – {COMPANY_GSTN}')
    set_font(run, font_size=FONT_SIZE_FOOTER)
    footer.space_after = Pt(2)

    footer2 = doc.add_paragraph()
    footer2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer2.add_run(f'Email - {COMPANY_EMAIL} Phone: {COMPANY_PHONE}')
    set_font(run, font_size=FONT_SIZE_FOOTER)
    footer2.space_after = Pt(6)

    confidential = doc.add_paragraph()
    confidential.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = confidential.add_run('CONFIDENTIAL 1')
    set_font(run, font_size=FONT_SIZE_FOOTER, bold=True)

    # ============ SAVE DOCUMENT ============
    filename = f"Offerletter_{data['first_name']}.docx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    doc.save(filepath)

    print(f"\n✅ Offer letter generated successfully!")
    print(f"📄 Saved as: {filepath}")

    # ============ SAVE ALSO AS PDF ============
    try:
        pdf_path = filepath.replace(".docx", ".pdf")
        convert(filepath, pdf_path)
        print(f"📄 PDF generated successfully: {pdf_path}")

        # ✅ Upload to Google Drive using OAuth
        upload_to_drive(pdf_path, DRIVE_FOLDER_ID, drive_service)

    except Exception as e:
        print(f"⚠️ Could not convert to PDF: {str(e)}")

    return filepath

# ==================== MAIN EXECUTION ====================

def main():
    print("=" * 70)
    print("🚀 ALPHA OBS LLP - OFFER LETTER AUTOMATION")
    print("=" * 70)

    print("\n📊 Step 1: Connecting to Google Sheets...")
    sheets_service = get_sheets_service()

    if sheets_service is None:
        print("\n❌ Failed to connect to Sheets. Please check service account.")
        return

    print("\n☁️ Step 2: Authenticating Google Drive (OAuth)...")
    drive_service = get_drive_service()

    if drive_service is None:
        print("\n⚠️ Google Drive authentication failed. Continuing without upload...")

    print("\n📊 Step 3: Reading data from sheet...")
    df = read_form_responses(sheets_service)

    if df is None:
        print("\n❌ Could not read sheet data.")
        return

    print("\n🧾 Step 4: Extracting latest response...")
    latest_data = get_latest_response(df)

    if latest_data is None:
        print("\n❌ No valid data found to generate offer letter.")
        return

    print("\n🧠 Step 5: Generating Offer Letter...")
    generate_offer_letter(latest_data, drive_service)

    print("\n🎉 Process completed successfully!")
    print("=" * 70)


if __name__ == '__main__':
    main()