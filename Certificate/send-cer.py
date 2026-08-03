import os
import pandas as pd
import smtplib
from datetime import datetime
from email.message import EmailMessage
from pptx import Presentation
import comtypes.client

# ==============================================================================
# CONFIGURATION
# ==============================================================================
EXCEL_FILE = "R&D Details.xlsx"
PPTX_TEMPLATE = "CERTIFICATE_TEMPLATE.pptx"  # Update with your certificate PPTX filename

# Sender Credentials
SENDER_EMAIL = "saicharanbhuthkuri468@gmail.com"
SENDER_PASSWORD = "gtuhlvdyrygvvmbb "  # App Password with spaces removed automatically below

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 465

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================
def replace_text_in_pptx(prs, replacements):
    """
    Replaces text placeholders inside shape text frames while preserving font sizes,
    formatting, and disabling PowerPoint's text-shrinking auto-fit behavior.
    """
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                # 1. Ensure word wrap is enabled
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
def generate_and_send_certificates():
    print("Reading Excel spreadsheet...")
    df = pd.read_excel(EXCEL_FILE)
    
    # Strip trailing/leading spaces from column headers
    df.columns = df.columns.str.strip()
    
    # Event Details configuration
    event_name = "R&D Innovation Workshop"  # Replace with actual Event Name
    event_date = datetime.now().strftime("%d-%m-%Y")  # Or a fixed string like "10th August 2026"
    
    # Clean App Password string
    app_password = SENDER_PASSWORD.replace(" ", "")

    # Establish SMTP connection outside the loop for efficiency
    with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as server:
        server.login(SENDER_EMAIL, app_password)
        
        for index, row in df.iterrows():
            participant_name = str(row.get('Full Name', '')).strip()
            recipient_email = str(row.get('Email Address', '')).strip()
            
            if not participant_name or not recipient_email:
                print(f"Skipping row {index + 1}: Missing name or email.")
                continue

            print(f"\n[{index + 1}/{len(df)}] Generating Certificate for: {participant_name}")
            
            # Placeholder mappings matching the PPTX Certificate template
            replacements = {
                "{{PARTICIPANT NAME}}": participant_name,
                "{{EVENT NAME}}": event_name,
                "{{DATE}}": event_date,
                # Bracket fallbacks
                "[PARTICIPANT NAME]": participant_name,
                "[EVENT NAME]": event_name,
                "[DATE]": event_date
            }
            
            # Step 1: Replace text in PPTX
            prs = Presentation(PPTX_TEMPLATE)
            replace_text_in_pptx(prs, replacements)
            
            # Safe filenames without special characters
            safe_name = "".join(c for c in participant_name if c.isalnum() or c in (' ', '_')).rstrip()
            temp_pptx = f"Temp_Cert_{safe_name}.pptx"
            pdf_filename = f"Certificate_{safe_name}.pdf"
            
            prs.save(temp_pptx)
            
            # Step 2: Convert PPTX to PDF
            convert_pptx_to_pdf(temp_pptx, pdf_filename)
            
            # Remove temp PPTX file
            if os.path.exists(temp_pptx):
                os.remove(temp_pptx)
            
            # Step 3: Draft Email
            msg = EmailMessage()
            msg['Subject'] = f"Certificate of Participation | Trinity College of Engineering & Technology"
            msg['From'] = SENDER_EMAIL
            msg['To'] = recipient_email
            
            msg.set_content(f"""Dear {participant_name},

Thank you for your enthusiastic participation in the {event_name} organized by Trinity College of Engineering and Technology, Peddapalli.

Please find attached your Certificate of Participation ({pdf_filename}).

We appreciate your innovative thinking and research efforts, and wish you continued success in your academic and professional endeavors.

Best regards,

R&D Cell
Trinity College of Engineering & Technology (Autonomous), Peddapalli
""")

            # Step 4: Attach PDF
            with open(pdf_filename, 'rb') as pdf_file:
                msg.add_attachment(
                    pdf_file.read(),
                    maintype='application',
                    subtype='pdf',
                    filename=pdf_filename
                )
            
            # Step 5: Send Email
            server.send_message(msg)
            print(f"Successfully sent certificate to: {recipient_email}")

            # Optional: Clean up generated PDF after sending
            if os.path.exists(pdf_filename):
                os.remove(pdf_filename)

    print("\nAll certificates generated and emailed successfully!")


if __name__ == "__main__":
    generate_and_send_certificates()
