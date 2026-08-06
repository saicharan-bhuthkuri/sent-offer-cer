const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const nodemailer = require('nodemailer');
const PizZip = require('pizzip');
const { execSync } = require('child_process');

// ==============================================================================
// CONFIGURATION
// ==============================================================================
const EXCEL_FILE = 'Marked_R&D_Volunteers_Registration_Details-v3.xlsx';
const PPTX_TEMPLATE = 'OFFER LETTER (1).pptx';

// Sender Credentials
const SENDER_EMAIL = 'recruitmentrd6@gmail.com';
const SENDER_PASSWORD = 'kohmtlqkeezrbewz'; // 16-character App Password

// Format today's date as DD-MM-YYYY
const today = new Date();
const dd = String(today.getDate()).padStart(2, '0');
const mm = String(today.getMonth() + 1).padStart(2, '0');
const yyyy = today.getFullYear();
const TODAY_DATE = `${dd}-${mm}-${yyyy}`;

// SMTP Transporter setup (Gmail SSL)
const transporter = nodemailer.createTransport({
    host: 'smtp.gmail.com',
    port: 465,
    secure: true,
    auth: {
        user: SENDER_EMAIL,
        pass: SENDER_PASSWORD.replace(/\s+/g, '')
    }
});

// ==============================================================================
// HELPER FUNCTIONS
// ==============================================================================

function getCellValue(cell) {
    if (!cell || cell.value === null || cell.value === undefined) return '';
    if (typeof cell.value === 'object' && cell.value.text) {
        return cell.value.text.toString().trim();
    }
    if (typeof cell.value === 'object' && cell.value.hyperlink) {
        return cell.value.hyperlink.toString().replace(/^mailto:/i, '').trim();
    }
    return cell.value.toString().trim();
}

// Helper: Escape XML special characters
function escapeXml(str) {
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
}

// XML-aware text replacement inside PPTX files with date single-line rule
function replacePlaceholdersInPptx(templatePath, outputPath, replacements) {
    const content = fs.readFileSync(templatePath, 'binary');
    const zip = new PizZip(content);

    Object.keys(zip.files).forEach((filename) => {
        if (filename.startsWith('ppt/slides/slide') && filename.endsWith('.xml')) {
            let slideXml = zip.file(filename).asText();

            // Rule: Disable word wrapping specifically for the shape containing Date placeholders
            slideXml = slideXml.replace(
                /(<p:sp\b[^>]*>(?:(?!<\/p:sp>).)*?{{D(?:ate|ata)}}(?:(?!<\/p:sp>).)*?<\/p:sp>)/gs,
                (spMatch) => {
                    return spMatch.replace(/<a:bodyPr\b([^>]*)>/g, (m, attrs) => {
                        if (attrs.includes('wrap=')) {
                            return `<a:bodyPr ${attrs.replace(/wrap="[^"]*"/, 'wrap="none"')}>`;
                        }
                        return `<a:bodyPr ${attrs} wrap="none">`;
                    });
                }
            );

            // Perform placeholder replacements
            Object.entries(replacements).forEach(([key, val]) => {
                const safeValue = escapeXml(val);
                const xmlKey = escapeXml(key);
                const keysToTry = Array.from(new Set([key, xmlKey]));

                keysToTry.forEach((k) => {
                    // Allow internal PowerPoint XML formatting tags between placeholder characters
                    const keyChars = k.split('');
                    const regexPattern = keyChars
                        .map((c) => c.replace(/[{}[\]\\^$.|?*+()]/g, '\\$&'))
                        .join('(?:<[^>]+>)*');

                    const flexRegex = new RegExp(regexPattern, 'g');
                    slideXml = slideXml.replace(flexRegex, safeValue);
                });
            });

            zip.file(filename, slideXml);
        }
    });

    const buffer = zip.generate({ type: 'nodebuffer' });
    fs.writeFileSync(outputPath, buffer);
}

// Helper: Convert PPTX to PDF using native Windows PowerPoint COM
function convertPptxToPdf(inputPptxPath, outputPdfPath) {
    const absInput = path.resolve(inputPptxPath);
    const absOutput = path.resolve(outputPdfPath);

    const escapedInput = absInput.replace(/\\/g, '\\\\');
    const escapedOutput = absOutput.replace(/\\/g, '\\\\');

    const psCommand = `
    $PowerPoint = New-Object -ComObject PowerPoint.Application;
    $Presentation = $PowerPoint.Presentations.Open('${escapedInput}');
    $Presentation.SaveAs('${escapedOutput}', 32);
    $Presentation.Close();
    $PowerPoint.Quit();
  `;

    execSync(`powershell -Command "${psCommand.replace(/\n/g, ' ')}"`);
}

// Helper: Find matching column header index dynamically
function findHeaderIndex(headers, possibleNames) {
    for (const name of possibleNames) {
        const index = headers.findIndex(
            (h) => h && h.toString().trim().toLowerCase() === name.toLowerCase()
        );
        if (index !== -1) return index;
    }
    return -1;
}

// ==============================================================================
// MAIN AUTOMATION WORKFLOW
// ==============================================================================
async function generateAndSendOffers() {
    console.log('Reading Excel spreadsheet...');

    if (!fs.existsSync(EXCEL_FILE)) {
        console.error(`Error: Excel file "${EXCEL_FILE}" not found.`);
        return;
    }

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(EXCEL_FILE);
    const worksheet = workbook.getWorksheet(1);

    // Read headers
    const headers = [];
    worksheet.getRow(1).eachCell((cell, colNumber) => {
        headers[colNumber] = getCellValue(cell);
    });

    const nameIndex = findHeaderIndex(headers, ['Full Name', 'Name', 'Student Name']);
    const emailIndex = findHeaderIndex(headers, ['Email Address', 'Email', 'Mail ID']);
    const refNoIndex = findHeaderIndex(headers, ['R&D/COORD/OFFER/2026-2027/001', 'Ref No', 'Ref. No.', 'Reference No']);
    const yearBranchIndex = findHeaderIndex(headers, ['Year & Branch', 'Year and Branch', 'Branch & Year', 'Year/Branch']);
    const deptNameIndex = findHeaderIndex(headers, ['Department Name', 'Department', 'Branch']);

    if (nameIndex === -1 || emailIndex === -1) {
        console.error('Error: Required columns ("Full Name" and "Email Address") could not be found.');
        console.log('Detected headers:', headers.filter(Boolean));
        return;
    }

    // Count valid rows
    let validRowsCount = 0;
    for (let i = 2; i <= worksheet.rowCount; i++) {
        const name = getCellValue(worksheet.getRow(i).getCell(nameIndex));
        if (name) validRowsCount++;
    }

    let rowCount = 0;

    for (let i = 2; i <= worksheet.rowCount; i++) {
        const row = worksheet.getRow(i);

        const studentName = getCellValue(row.getCell(nameIndex));
        const recipientEmail = getCellValue(row.getCell(emailIndex));
        const refNo = refNoIndex !== -1 ? getCellValue(row.getCell(refNoIndex)) : '';
        const yearBranch = yearBranchIndex !== -1 ? getCellValue(row.getCell(yearBranchIndex)) : '';
        const deptName = deptNameIndex !== -1 ? getCellValue(row.getCell(deptNameIndex)) : '';

        if (!studentName) continue;

        rowCount++;
        console.log(`\n[${rowCount}/${validRowsCount}] Processing offer letter for: ${studentName}`);

        if (!recipientEmail || !recipientEmail.includes('@')) {
            console.error(`Skipping ${studentName}: Invalid email address ("${recipientEmail}").`);
            continue;
        }

        const safeName = studentName.replace(/[^a-zA-Z0-9_\s]/g, '').trim();
        const tempPptx = `Temp_${safeName}.pptx`;
        const pdfFilename = `Offer_Letter_${safeName}.pdf`;

        // Map of template placeholders to replace
        const replacements = {
            '{{R&D/COORD/OFFER/2026-2027/001}}': refNo,
            '{{Year & Branch}}': yearBranch,
            '{{Department Name}}': deptName,
            '{{Student Name}}': studentName,
            '{{Data}}': TODAY_DATE,
            '{{Date}}': TODAY_DATE,
            // Single-bracket / plain string fallbacks
            'R&D/COORD/OFFER/2026-2027/001': refNo,
            '[Year & Branch]': yearBranch,
            '[Department Name]': deptName,
            '[Student Name]': studentName
        };

        try {
            // Step 1: Replace placeholder text in PPTX & apply single-line date rule
            replacePlaceholdersInPptx(PPTX_TEMPLATE, tempPptx, replacements);

            // Step 2: Convert PPTX to PDF
            convertPptxToPdf(tempPptx, pdfFilename);

            // Step 3: Compose Email Message
            const mailOptions = {
                from: SENDER_EMAIL,
                to: recipientEmail,
                subject: `Offer of Appointment – Student Coordinator (R&D Cell) | ${studentName}`,
                text: `Dear ${studentName},

Congratulations!

The Research & Development (R&D) Cell of Trinity College of Engineering & Technology (Autonomous), Peddapalli, is pleased to offer you the role of Student Coordinator – ${deptName || yearBranch} for the academic year 2026–2027.

Please find attached your official offer letter (${pdfFilename}).

We look forward to your active participation in building a vibrant research culture in our institution.

Best regards,

Dr. Mani Ganesh / Dr. Vootla Ashok Kumar
R&D Cell
Trinity College of Engineering & Technology (Autonomous), Peddapalli`,
                attachments: [
                    {
                        filename: pdfFilename,
                        path: path.resolve(pdfFilename)
                    }
                ]
            };

            // Step 4: Send Email
            await transporter.sendMail(mailOptions);
            console.log(` Successfully emailed offer letter to: ${recipientEmail}`);

        } catch (err) {
            console.error(`Failed to process offer for ${studentName}:`, err.message);
        } finally {
            // Step 5: Cleanup temporary files
            if (fs.existsSync(tempPptx)) fs.unlinkSync(tempPptx);
            if (fs.existsSync(pdfFilename)) fs.unlinkSync(pdfFilename);
        }
    }

    console.log('\n All offer letters generated, emailed, and cleaned up successfully!');
}

generateAndSendOffers().catch(console.error);