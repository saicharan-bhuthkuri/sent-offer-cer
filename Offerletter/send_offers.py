import os
import pandas as pd
import smtplib
from datetime import datetime
from email.message import EmailMessage
from pptx import Presentation
from pptx.util import Inches
import comtypes.client

# ==============================================================================
# CONFIGURATION
# ==============================================================================
EXCEL_FILE = "Marked_R&D_Volunteers_Registration_Details-v3.xlsx"
PPTX_TEMPLATE = "OFFER LETTER (1).pptx"

# Sender Credentials
SENDER_EMAIL = "recruitmentrd6@gmail.com"
SENDER_PASSWORD = "kohmtlqkeezrbewz"  # 16-character App Password

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 465

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================
def replace_text_in_pptx(prs, replacements):
    """
    Replaces text placeholders inside shape text frames while preserving font sizes.
    Applies single-line wrapping rules strictly to the date placeholder frame.
    """
    date_keys = ["{{Data}}", "{{Date}}"]

    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                
                # Check if this specific text box contains a date placeholder
                is_date_box = any(dk in shape.text_frame.text for dk in date_keys)

                if is_date_box:
                    # Apply single-line properties ONLY to the date frame
                    shape.text_frame.word_wrap = False
                    shape.text_frame.margin_left = Inches(0.05)
                    shape.text_frame.margin_right = Inches(0.05)
                else:
                    # Keep default word wrap enabled for all other text frames
                    shape.text_frame.word_wrap = True

                for paragraph in shape.text_frame.paragraphs:
                    for key, val in replacements.items():
                        if key in paragraph.text:
                            # Replace at run-level to preserve original font styling
                            for run in paragraph.runs:
                                if key in run.text:
                                    run.text = run.text.replace(key, str(val))
                            
                            # Fallback if placeholder was split across multiple runs
                            if key in paragraph.text:
                                paragraph.text = paragraph.text.replace(key, str(val))


def convert_pptx_to_pdf(input_pptx_path, output_pdf_path):
    """
    Converts a PowerPoint presentation to a PDF document using Microsoft PowerPoint.
    """
    powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
    powerpoint.Visible = 1
    
    abs_pptx = os.path.abspath(input_pptx_path)
    abs_pdf = os.path.abspath(output_pdf_path)
    
    deck = powerpoint.Presentations.Open(abs_pptx)
    deck.SaveAs(abs_pdf, 32)  # 32 = pptSaveAsPDF format
    deck.Close()
    powerpoint.Quit()


# ==============================================================================
# MAIN AUTOMATION WORKFLOW
# ==============================================================================
def generate_and_send_offers():
    print("Reading Excel spreadsheet...")
    df = pd.read_excel(EXCEL_FILE)
    
    # Strip trailing/leading spaces from column headers
    df.columns = df.columns.str.strip()
    
    today_date = datetime.now().strftime("%d-%m-%Y")
    
    print("Connecting to Gmail SMTP server...")
    with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as server:
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        print("Authentication successful!")

        for index, row in df.iterrows():
            student_name = str(row.get('Full Name', '')).strip()
            recipient_email = str(row.get('Email Address', '')).strip()
            ref_no = str(row.get('R&D/COORD/OFFER/2026-2027/001', '')).strip()
            year_branch = str(row.get('Year & Branch', '')).strip()
            dept_name = str(row.get('Department Name', row.get('Branch', ''))).strip()
            
            print(f"\n[{index + 1}/{len(df)}] Processing offer letter for: {student_name}")
            
            # Placeholder dictionary mapping Excel values to PPTX tags
            replacements = {
                "{{R&D/COORD/OFFER/2026-2027/001}}": ref_no,
                "{{Data}}": today_date,
                "{{Date}}": today_date,
                "{{Student Name}}": student_name,
                "{{Year & Branch}}": year_branch,
                "{{Department Name}}": dept_name,
                # Single-bracket fallbacks
                "R&D/COORD/OFFER/2026-2027/001": ref_no,
                "[Student Name]": student_name,
                "[Year & Branch]": year_branch,
                "[Department Name]": dept_name
            }
            
            temp_pptx = f"Temp_{student_name}.pptx"
            pdf_filename = f"Offer_Letter_{student_name}.pdf"

            try:
                # Step 1: Open PPTX template & replace placeholder text
                prs = Presentation(PPTX_TEMPLATE)
                replace_text_in_pptx(prs, replacements)
                prs.save(temp_pptx)
                
                # Step 2: Convert populated PPTX to PDF document
                convert_pptx_to_pdf(temp_pptx, pdf_filename)
                
                # Step 3: Compose Email Message
                msg = EmailMessage()
                msg['Subject'] = f"Offer of Appointment – Student Coordinator (R&D Cell) | {student_name}"
                msg['From'] = SENDER_EMAIL
                msg['To'] = recipient_email
                
                msg.set_content(f"""Dear {student_name},

Congratulations!

The Research & Development (R&D) Cell of Trinity College of Engineering & Technology (Autonomous), Peddapalli, is pleased to offer you the role of Student Coordinator – {dept_name} for the academic year 2026–2027.

Please find attached your official offer letter ({pdf_filename}).

We look forward to your active participation in building a vibrant research culture in our institution.

Best regards,

Dr. Mani Ganesh / Dr. Vootla Ashok Kumar
R&D Cell
Trinity College of Engineering & Technology (Autonomous), Peddapalli
""")

                # Step 4: Attach PDF Document
                with open(pdf_filename, 'rb') as pdf_file:
                    msg.add_attachment(
                        pdf_file.read(),
                        maintype='application',
                        subtype='pdf',
                        filename=pdf_filename
                    )
                
                # Step 5: Send Email
                server.send_message(msg)
                print(f" Successfully emailed offer letter to: {recipient_email}")

            finally:
                # Step 6: Clean up temporary files (both PPTX and PDF)
                if os.path.exists(temp_pptx):
                    os.remove(temp_pptx)

                if os.path.exists(pdf_filename):
                    os.remove(pdf_filename)

    print("\n All offer letters generated, emailed, and cleaned up successfully!")


if __name__ == "__main__":
    generate_and_send_offers()