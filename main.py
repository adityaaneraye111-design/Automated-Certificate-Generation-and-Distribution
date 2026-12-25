import pandas as pd
from docx import Document
import os
import subprocess
import smtplib
from email.message import EmailMessage
from docx2pdf import convert

# ====== BASE DIRECTORY ======
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ====== PATHS ======
EXCEL_PATH = os.path.join(BASE_DIR, "Attendance_sheet_2.xlsx")
TEMPLATE_PATH = os.path.join(BASE_DIR, "Certificate Template (1).docx")
OUTPUT_FOLDER = os.path.join(BASE_DIR, "certificates")

# ====== EMAIL CONFIG ======
EMAIL_USER = "gfgcampusbody.coeambajogai2133@gmail.com"

EMAIL_PASS = "xqraohlvydgbxrgo"#os.getenv("EMAIL_PASS") 


BASE_CERT_ID = 94030427817

# ====== CREATE OUTPUT FOLDER ======
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# ====== LOAD EXCEL ======
df = pd.read_excel(EXCEL_PATH)
df.columns = df.columns.str.strip()

# remove unwanted columns
df = df.loc[:, ~df.columns.str.contains('^Unnamed')]
print("Detected Columns:", df.columns)

# ====== CLEAN DATA ======
df["First Name"] = df["First Name"].astype(str).str.strip()
df["Last Name"] = df["Last Name"].astype(str).str.strip()
df["Email"] = df["Email"].astype(str).str.strip()

df = df[df["First Name"] != ""]
df = df[df["Email"] != ""]


if "Approval Status" in df.columns:
    df["Approval Status"] = df["Approval Status"].astype(str).str.strip().str.lower()
    df = df[df["Approval Status"] == "approved"]

print("Total rows to process:", len(df))

# ====== TEXT REPLACEMENT FUNCTIONS ======
def replace_in_paragraph(para, replacements):
    full_text = "".join(run.text for run in para.runs)
    
    # If no placeholders are in this paragraph, skip it
    if not any(key in full_text for key in replacements):
        return

    # Save the original font formatting so we don't lose your template's style
    orig_font_name = para.runs[0].font.name if para.runs else None
    orig_font_size = para.runs[0].font.size if para.runs else None
    orig_bold = para.runs[0].font.bold if para.runs else None

    # Clear the existing text
    for run in para.runs:
        run.text = ""

    # Special handling to make <<NAME>> bold
    if "<<NAME>>" in full_text:
        # Split the text around the <<NAME>> placeholder
        parts = full_text.split("<<NAME>>")
        
        for i, part in enumerate(parts):
            # 1. Add the regular text 
            normal_text = part
            for key, value in replacements.items():
                if key != "<<NAME>>":
                    normal_text = normal_text.replace(key, value)
            
            if normal_text:
                run = para.add_run(normal_text)
                run.font.name = orig_font_name
                run.font.size = orig_font_size
                run.font.bold = orig_bold

            # 2. Add the NAME in bold (inserted between the text parts)
            if i < len(parts) - 1:
                bold_run = para.add_run(replacements["<<NAME>>"])
                bold_run.font.name = orig_font_name
                bold_run.font.size = orig_font_size
                bold_run.font.bold = True  # <--- THIS FORCES THE BOLDING

    # Standard replacement for paragraphs without the name (like the Header ID)
    else:
        for key, value in replacements.items():
            full_text = full_text.replace(key, value)
            
        run = para.add_run(full_text)
        run.font.name = orig_font_name
        run.font.size = orig_font_size
        run.font.bold = orig_bold

def replace_text(doc, replacements):
    # 1. Search in main document body
    for para in doc.paragraphs:
        replace_in_paragraph(para, replacements)
        
    # 2. Search inside body tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    replace_in_paragraph(para, replacements)

    # 3. Search inside HEADERS
    for section in doc.sections:
        # Check standard header paragraphs
        for para in section.header.paragraphs:
            replace_in_paragraph(para, replacements)
            
        # Check tables inside the header
        for table in section.header.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        replace_in_paragraph(para, replacements)

# ====== EMAIL FUNCTION ======
def send_email(to, name, attachment_path):
    msg = EmailMessage()
    msg["Subject"] = "Your Certificate of Participation"
    msg["From"] = EMAIL_USER
    msg["To"] = to

    msg.set_content(f"Hello {name},\n\nPlease find your certificate attached.\n\nRegards")

    with open(attachment_path, "rb") as f:
        file_data = f.read()
        file_name = os.path.basename(attachment_path)

    msg.add_attachment(file_data, maintype="application", subtype="pdf", filename=file_name)

    with smtplib.SMTP("smtp.gmail.com", 587) as smtp:
        smtp.starttls()
        smtp.login(EMAIL_USER, EMAIL_PASS)
        smtp.send_message(msg)

# ====== MAIN LOOP ======
for i, row in df.iterrows():
    try:
        print(f"\n🔄 Processing row {i}")

        # ====== DATA ======
        name = f"{row['First Name']} {row['Last Name']}".strip()
        email = row["Email"]

        print("Name:", name)
        print("Email:", email)

        index = i + 1
        cert_id = BASE_CERT_ID + index

        # ====== LOAD TEMPLATE ======
        doc = Document(TEMPLATE_PATH)

        # ====== REPLACE PLACEHOLDERS ======
        # Ensure these perfectly match the text in your Word document
        replacements = {
            "<<NAME>>": name,
            "<<CERTIFICATE ID>>": str(cert_id)
        }

        replace_text(doc, replacements)

        # ====== SAVE DOCX ======
        safe_name = name.replace(" ", "_")
        docx_path = os.path.join(OUTPUT_FOLDER, f"{safe_name}.docx")
        doc.save(docx_path)

        print("✅ DOCX saved:", docx_path)

        # ====== CONVERT TO PDF ======
        pdf_path = os.path.join(OUTPUT_FOLDER, f"{safe_name}.pdf")
        
        # This will use MS Word to convert the file perfectly
        convert(docx_path, pdf_path)
        
        print("✅ PDF created:", pdf_path)

        pdf_path = os.path.join(OUTPUT_FOLDER, f"{safe_name}.pdf")
        print("✅ PDF created:", pdf_path)

        # ====== SEND EMAIL ======
        send_email(email, name, pdf_path)
        print(f"📧 Email sent to {name}")

    except Exception as e:
        print(f"❌ Error at row {i}: {e}")

print("\n🎉 All done!")