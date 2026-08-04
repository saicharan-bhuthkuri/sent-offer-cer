import os
import smtplib
import logging
import threading
from datetime import datetime
from email.message import EmailMessage
from pptx import Presentation
from pptx.util import Inches
import comtypes.client
from dotenv import load_dotenv

load_dotenv()

# Logger setup
logger = logging.getLogger(__name__)

# Threading lock for PowerPoint COM automation
powerpoint_lock = threading.Lock()

# Email Config
SENDER_EMAIL = os.getenv("SENDER_EMAIL", "recruitmentrd6@gmail.com")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD", "kohmtlqkeezrbewz")
SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "465"))

# Template paths (read from env with absolute fallback, or relative path)
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
default_cert_path = os.path.join(os.path.dirname(BASE_DIR), "Certificate", "CERTIFICATE_TEMPLATE.pptx")
default_offer_path = os.path.join(os.path.dirname(BASE_DIR), "Offerletter", "OFFER LETTER (1).pptx")

CERTIFICATE_TEMPLATE = os.getenv("CERTIFICATE_TEMPLATE_PATH", default_cert_path)
OFFER_TEMPLATE = os.getenv("OFFER_TEMPLATE_PATH", default_offer_path)

def replace_text_in_certificate(prs, replacements):
    """
    Replaces text placeholders inside shape text frames while preserving font sizes,
    formatting, and disabling PowerPoint's text-shrinking auto-fit behavior.
    """
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                shape.text_frame.word_wrap = True
                for paragraph in shape.text_frame.paragraphs:
                    for key, val in replacements.items():
                        if key in paragraph.text:
                            for run in paragraph.runs:
                                if key in run.text:
                                    run.text = run.text.replace(key, str(val))
                            if key in paragraph.text:
                                paragraph.text = paragraph.text.replace(key, str(val))

def replace_text_in_offer(prs, replacements):
    """
    Replaces text placeholders inside shape text frames while preserving font sizes.
    Applies single-line wrapping rules strictly to the date placeholder frame.
    """
    date_keys = ["{{Data}}", "{{Date}}"]
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                is_date_box = any(dk in shape.text_frame.text for dk in date_keys)
                if is_date_box:
                    shape.text_frame.word_wrap = False
                    shape.text_frame.margin_left = Inches(0.05)
                    shape.text_frame.margin_right = Inches(0.05)
                else:
                    shape.text_frame.word_wrap = True

                for paragraph in shape.text_frame.paragraphs:
                    for key, val in replacements.items():
                        if key in paragraph.text:
                            for run in paragraph.runs:
                                if key in run.text:
                                    run.text = run.text.replace(key, str(val))
                            if key in paragraph.text:
                                paragraph.text = paragraph.text.replace(key, str(val))

def convert_pptx_to_pdf_locked(input_pptx_path, output_pdf_path):
    """
    Converts a PowerPoint presentation to a PDF using PowerPoint COM API.
    Uses a thread lock and initializes COM on the current thread for safety.
    """
    abs_pptx = os.path.abspath(input_pptx_path)
    abs_pdf = os.path.abspath(output_pdf_path)

    logger.info(f"Acquiring lock for PowerPoint conversion: {abs_pptx} -> {abs_pdf}")
    with powerpoint_lock:
        logger.info("Initializing COM library...")
        comtypes.CoInitialize()
        try:
            logger.info("Creating PowerPoint Application object...")
            powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
            powerpoint.Visible = 1  # Required by powerpoint automation
            
            logger.info(f"Opening presentation: {abs_pptx}")
            deck = powerpoint.Presentations.Open(abs_pptx)
            
            logger.info(f"Saving as PDF: {abs_pdf}")
            deck.SaveAs(abs_pdf, 32)  # 32 = pptSaveAsPDF format
            
            logger.info("Closing presentation...")
            deck.Close()
            
            logger.info("Quitting PowerPoint application...")
            powerpoint.Quit()
        except Exception as e:
            logger.error(f"COM conversion failed: {e}")
            raise e
        finally:
            logger.info("Uninitializing COM library...")
            comtypes.CoUninitialize()

def send_email_with_attachment(recipient_email, subject, body, attachment_path, attachment_name):
    """
    Sends an email with an attachment using secure Gmail SMTP.
    Attempts fallback to alternative ports if a connection timeout occurs.
    """
    clean_password = SENDER_PASSWORD.replace(" ", "")
    
    msg = EmailMessage()
    msg['Subject'] = subject
    msg['From'] = SENDER_EMAIL
    msg['To'] = recipient_email
    msg.set_content(body)
    
    with open(attachment_path, 'rb') as f:
        msg.add_attachment(
            f.read(),
            maintype='application',
            subtype='pdf',
            filename=attachment_name
        )
        
    # Attempt 1: Primary SMTP Connection
    logger.info(f"Attempting SMTP connection to {SMTP_SERVER}:{SMTP_PORT}...")
    connected = False
    last_error = None
    
    try:
        if SMTP_PORT == 465:
            # SSL
            with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, timeout=12.0) as server:
                server.login(SENDER_EMAIL, clean_password)
                server.send_message(msg)
            connected = True
            logger.info(f"Email successfully sent to {recipient_email} via port 465 SSL.")
        else:
            # STARTTLS or Plain
            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=12.0) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(SENDER_EMAIL, clean_password)
                server.send_message(msg)
            connected = True
            logger.info(f"Email successfully sent to {recipient_email} via port {SMTP_PORT} STARTTLS.")
    except Exception as e:
        last_error = e
        logger.warning(f"Primary SMTP connection failed on port {SMTP_PORT}: {e}")

    # Fallback Attempt: If port 465 failed, try port 587 STARTTLS automatically!
    if not connected and SMTP_PORT == 465:
        logger.info("Primary port 465 failed. Attempting self-healing fallback to port 587 (STARTTLS)...")
        try:
            with smtplib.SMTP(SMTP_SERVER, 587, timeout=12.0) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(SENDER_EMAIL, clean_password)
                server.send_message(msg)
            connected = True
            logger.info(f"Email successfully sent to {recipient_email} via self-healing port 587 fallback!")
        except Exception as e:
            last_error = e
            logger.error(f"Fallback SMTP connection on port 587 also failed: {e}")

    if not connected:
        if last_error is None:
            raise RuntimeError("SMTP connection failed to establish on all ports.")
        error_msg = str(last_error)
        if "timed out" in error_msg.lower() or "10060" in error_msg:
            raise TimeoutError(
                "SMTP connection timed out. Outbound traffic on ports 465 and 587 is blocked by your current network/firewall. "
                "Please switch to a different network (like a mobile hotspot or home Wi-Fi) or disable any local antivirus block."
            ) from last_error
        else:
            raise last_error

def generate_and_email_certificate(name: str, email: str, event_name: str, event_date: str):
    """
    Fills PPTX template, converts it to PDF, emails it, and cleans up temp files.
    """
    if not os.path.exists(CERTIFICATE_TEMPLATE):
        raise FileNotFoundError(f"Certificate template PPTX not found at: {CERTIFICATE_TEMPLATE}")
        
    safe_name = "".join(c for c in name if c.isalnum() or c in (' ', '_')).rstrip()
    temp_pptx = f"Temp_Cert_{safe_name}.pptx"
    pdf_filename = f"Certificate_{safe_name}.pdf"
    
    replacements = {
        "{{PARTICIPANT NAME}}": name,
        "{{EVENT NAME}}": event_name,
        "{{DATE}}": event_date,
        "[PARTICIPANT NAME]": name,
        "[EVENT NAME]": event_name,
        "[DATE]": event_date
    }
    
    try:
        # Step 1: Open PPTX and replace tags
        prs = Presentation(CERTIFICATE_TEMPLATE)
        replace_text_in_certificate(prs, replacements)
        prs.save(temp_pptx)
        
        # Step 2: Convert to PDF (COM automation)
        convert_pptx_to_pdf_locked(temp_pptx, pdf_filename)
        
        # Step 3: Compose Email
        subject = "Certificate of Participation | Trinity College of Engineering & Technology"
        body = f"""Dear {name},

Thank you for your enthusiastic participation in the {event_name} organized by Trinity College of Engineering and Technology, Peddapalli.

Please find attached your Certificate of Participation ({pdf_filename}).

We appreciate your innovative thinking and research efforts, and wish you continued success in your academic and professional endeavors.

Best regards,

R&D Cell
Trinity College of Engineering & Technology (Autonomous), Peddapalli
"""
        # Step 4: Send Email
        send_email_with_attachment(email, subject, body, pdf_filename, pdf_filename)
        
    finally:
        # Step 5: Clean up temp files
        if os.path.exists(temp_pptx):
            try:
                os.remove(temp_pptx)
            except Exception as e:
                logger.warning(f"Could not remove temp PPTX {temp_pptx}: {e}")
                
        if os.path.exists(pdf_filename):
            try:
                os.remove(pdf_filename)
            except Exception as e:
                logger.warning(f"Could not remove PDF {pdf_filename}: {e}")

def generate_and_email_offer(name: str, email: str, year_branch: str, department: str, ref_no: str):
    """
    Fills PPTX template, converts it to PDF, emails it, and cleans up temp files.
    """
    if not os.path.exists(OFFER_TEMPLATE):
        raise FileNotFoundError(f"Offer template PPTX not found at: {OFFER_TEMPLATE}")
        
    today_date = datetime.now().strftime("%d-%m-%Y")
    temp_pptx = f"Temp_Offer_{name}.pptx"
    pdf_filename = f"Offer_Letter_{name}.pdf"
    
    replacements = {
        "{{R&D/COORD/OFFER/2026-2027/001}}": ref_no,
        "{{Data}}": today_date,
        "{{Date}}": today_date,
        "{{Student Name}}": name,
        "{{Year & Branch}}": year_branch,
        "{{Department Name}}": department,
        "R&D/COORD/OFFER/2026-2027/001": ref_no,
        "[Student Name]": name,
        "[Year & Branch]": year_branch,
        "[Department Name]": department
    }
    
    try:
        # Step 1: Open PPTX and replace tags
        prs = Presentation(OFFER_TEMPLATE)
        replace_text_in_offer(prs, replacements)
        prs.save(temp_pptx)
        
        # Step 2: Convert to PDF
        convert_pptx_to_pdf_locked(temp_pptx, pdf_filename)
        
        # Step 3: Compose Email
        subject = f"Offer of Appointment – Student Coordinator (R&D Cell) | {name}"
        body = f"""Dear {name},

Congratulations!

The Research & Development (R&D) Cell of Trinity College of Engineering & Technology (Autonomous), Peddapalli, is pleased to offer you the role of Student Coordinator – {department} for the academic year 2026–2027.

Please find attached your official offer letter ({pdf_filename}).

We look forward to your active participation in building a vibrant research culture in our institution.

Best regards,

Dr. Mani Ganesh / Dr. Vootla Ashok Kumar
R&D Cell
Trinity College of Engineering & Technology (Autonomous), Peddapalli
"""
        # Step 4: Send Email
        send_email_with_attachment(email, subject, body, pdf_filename, pdf_filename)
        
    finally:
        # Step 5: Clean up temp files
        if os.path.exists(temp_pptx):
            try:
                os.remove(temp_pptx)
            except Exception as e:
                logger.warning(f"Could not remove temp PPTX {temp_pptx}: {e}")
                
        if os.path.exists(pdf_filename):
            try:
                os.remove(pdf_filename)
            except Exception as e:
                logger.warning(f"Could not remove PDF {pdf_filename}: {e}")
