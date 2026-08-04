import os
import sys
import asyncio
import logging

# Ensure parent folder is in the path
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from backend.auth import hash_password, verify_password
from backend.database import (
    save_certificate_request,
    save_offer_request,
    get_all_certificates,
    get_all_offers,
    get_admin_by_username
)
from backend.document_service import (
    generate_and_email_certificate,
    generate_and_email_offer,
    CERTIFICATE_TEMPLATE,
    OFFER_TEMPLATE
)

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("TestApp")

async def run_tests():
    logger.info("========================================")
    logger.info("RUNNING SYSTEM INTEGRATION TESTS")
    logger.info("========================================")

    # 1. Test Auth Hashing
    logger.info("\n1. Testing Hashing and Authentication...")
    test_password = "adminpassword123"
    hashed = hash_password(test_password)
    logger.info(f"Hashed: {hashed}")
    
    is_valid = verify_password(test_password, hashed)
    logger.info(f"Verify Correct Password: {is_valid}")
    assert is_valid == True, "Verification failed for correct password!"
    
    is_invalid = verify_password("wrongpassword", hashed)
    logger.info(f"Verify Incorrect Password: {is_invalid}")
    assert is_invalid == False, "Verification succeeded for wrong password!"
    
    logger.info("Auth Hashing Tests: PASSED")

    # 2. Test Database Operations
    logger.info("\n2. Testing Database Connections and Queries...")
    test_name = "Test Student Integration"
    test_email = "saicharanbhuthkuri468@gmail.com" # Using student email from git
    
    # Save Certificate Request
    logger.info("Saving Certificate request to Turso...")
    await save_certificate_request(
        name=test_name,
        email=test_email,
        event_name="R&D Integration Expo",
        event_date="05-08-2026"
    )
    
    # Save Offer Request (Verify Auto-Ref-No)
    logger.info("Saving Offer request to Turso...")
    ref_no = await save_offer_request(
        name=test_name,
        email=test_email,
        year_branch="III B.Tech CSE",
        department="Computer Science & Engineering"
    )
    logger.info(f"Auto-generated Reference Number: {ref_no}")
    assert ref_no.startswith("R&D/COORD/OFFER/"), "Ref No format invalid!"

    # Retrieve all certs and verify
    logger.info("Fetching Certificate submissions...")
    certs = await get_all_certificates()
    logger.info(f"Found {len(certs)} certificate submissions.")
    last_cert = next((c for c in certs if c["name"] == test_name), None)
    assert last_cert is not None, "Failed to retrieve certificate request!"
    logger.info(f"Successfully verified certificate database record: {last_cert}")

    # Retrieve all offers and verify
    logger.info("Fetching Offer submissions...")
    offers = await get_all_offers()
    logger.info(f"Found {len(offers)} offer submissions.")
    last_offer = next((o for o in offers if o["name"] == test_name), None)
    assert last_offer is not None, "Failed to retrieve offer request!"
    logger.info(f"Successfully verified offer database record: {last_offer}")

    # Verify admin table seed
    logger.info("Verifying admin account exists...")
    admin = await get_admin_by_username("charan")
    assert admin is not None, "Admin charan not found!"
    logger.info(f"Found admin record: {admin['username']} with role: {admin['role']}")

    logger.info("Database Tests: PASSED")

    # 3. Test PowerPoint COM Automation PDF generation
    logger.info("\n3. Testing PowerPoint COM Automation...")
    logger.info(f"Cert Template: {CERTIFICATE_TEMPLATE}")
    logger.info(f"Offer Template: {OFFER_TEMPLATE}")
    
    # Let's verify templates exist
    assert os.path.exists(CERTIFICATE_TEMPLATE), "Certificate template PPTX missing!"
    assert os.path.exists(OFFER_TEMPLATE), "Offer template PPTX missing!"
    
    logger.info("Note: PowerPoint will open and convert PPTX files to PDF. Proceeding...")
    
    # We will test the local PPTX generation and conversion manually via the service.
    # To avoid spamming actual emails, we can import generate_and_email functions and check if they execute.
    # Wait, the generate_and_email functions send emails. We can write a custom local mock function
    # that converts PPTX to PDF and saves it locally, proving the PowerPoint COM system works!
    from backend.document_service import replace_text_in_certificate, convert_pptx_to_pdf_locked
    from pptx import Presentation
    
    temp_pptx = "test_temp.pptx"
    temp_pdf = "test_temp.pdf"
    
    try:
        # Load certificate template
        prs = Presentation(CERTIFICATE_TEMPLATE)
        replace_text_in_certificate(prs, {"{{PARTICIPANT NAME}}": "COM Test Student", "{{EVENT NAME}}": "COM EXPO", "{{DATE}}": "05-08-2026"})
        prs.save(temp_pptx)
        logger.info("Temp PPTX saved.")
        
        # Convert
        convert_pptx_to_pdf_locked(temp_pptx, temp_pdf)
        logger.info("PDF conversion succeeded!")
        
        assert os.path.exists(temp_pdf), "Converted PDF not found!"
        logger.info(f"PDF successfully generated: {os.path.abspath(temp_pdf)}")
        
    finally:
        # Cleanup
        if os.path.exists(temp_pptx):
            os.remove(temp_pptx)
        if os.path.exists(temp_pdf):
            os.remove(temp_pdf)
            logger.info("Cleaned up test files.")

    logger.info("\nCOM Automation Tests: PASSED")
    logger.info("========================================")
    logger.info("ALL INTEGRATION TESTS PASSED SUCCESSFULLY!")
    logger.info("========================================")

if __name__ == "__main__":
    asyncio.run(run_tests())
