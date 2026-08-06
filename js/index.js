const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const nodemailer = require('nodemailer');
const PizZip = require('pizzip');
const { execSync } = require('child_process');

// ==============================================================================
// CONFIGURATION
// ==============================================================================
const EXCEL_FILE = 'R&D Details.xlsx';
const PPTX_TEMPLATE = 'CERTIFICATE_TEMPLATE.pptx';

const SENDER_EMAIL = 'recruitmentrd6@gmail.com';
const SENDER_PASSWORD = 'kohmtlqkeezrbewz'; // 16-character App Password

const EVENT_NAME = 'R&D EXPO';
const EVENT_DATE = '03 August 2026';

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

// Helper: Safely extract text from Excel cells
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

// Helper: Replace text inside the PPTX slide XML files
function replacePlaceholdersInPptx(templatePath, outputPath, replacements) {
    const content = fs.readFileSync(templatePath, 'binary');
    const zip = new PizZip(content);

    // Iterate over files in PPTX archive (slides are inside ppt/slides/)
    Object.keys(zip.files).forEach((filename) => {
        if (filename.startsWith('ppt/slides/slide') && filename.endsWith('.xml')) {
            let slideXml = zip.file(filename).asText();

            // Replace placeholders
            Object.entries(replacements).forEach(([key, val]) => {
                // Escaping HTML/XML special characters in text values
                const safeValue = String(val)
                    .replace(/&/g, '&amp;')
                    .replace(/</g, '&lt;')
                    .replace(/>/g, '&gt;');

                // Handle placeholders broken across PPTX XML runs/tags
                const regex = new RegExp(key.replace(/[{}[\]]/g, '\\$&'), 'g');
                slideXml = slideXml.replace(regex, safeValue);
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

// ==============================================================================
// MAIN WORKFLOW
// ==============================================================================
async function generateAndSendCertificates() {
    console.log('Reading Excel spreadsheet...');

    if (!fs.existsSync(EXCEL_FILE)) {
        console.error(`Error: Could not find Excel file '${EXCEL_FILE}'.`);
        return;
    }

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(EXCEL_FILE);
    const worksheet = workbook.getWorksheet(1);

    // Parse headers from row 1
    const headers = [];
    worksheet.getRow(1).eachCell((cell, colNumber) => {
        headers[colNumber] = getCellValue(cell);
    });

    const nameIndex = headers.indexOf('Full Name');
    const emailIndex = headers.indexOf('Email Address');

    if (nameIndex === -1 || emailIndex === -1) {
        console.error('Error: Required columns "Full Name" or "Email Address" not found in Row 1.');
        return;
    }

    let rowCount = 0;
    const totalRows = worksheet.rowCount - 1;

    for (let i = 2; i <= worksheet.rowCount; i++) {
        const row = worksheet.getRow(i);
        const participantName = getCellValue(row.getCell(nameIndex));
        const recipientEmail = getCellValue(row.getCell(emailIndex));

        if (!participantName) continue;

        rowCount++;
        console.log(`\n[${rowCount}/${totalRows}] Processing: ${participantName}`);

        if (!recipientEmail || !recipientEmail.includes('@')) {
            console.error(`Skipping ${participantName}: Invalid email address ("${recipientEmail}").`);
            continue;
        }

        const safeName = participantName.replace(/[^a-zA-Z0-9_\s]/g, '').trim();
        const tempPptx = `Temp_Cert_${safeName}.pptx`;
        const pdfFilename = `Certificate_${safeName}.pdf`;

        // Map of template placeholders to replace
        const replacements = {
            '{{PARTICIPANT NAME}}': participantName,
            '{{EVENT NAME}}': EVENT_NAME,
            '{{DATE}}': EVENT_DATE,
            '[[PARTICIPANT NAME]]': participantName,
            '[[EVENT NAME]]': EVENT_NAME,
            '[[DATE]]': EVENT_DATE
        };

        try {
            // Step 1: Inject details into PPTX
            replacePlaceholdersInPptx(PPTX_TEMPLATE, tempPptx, replacements);

            // Step 2: Convert PPTX with updated text to PDF
            convertPptxToPdf(tempPptx, pdfFilename);

            // Step 3: Draft email
            const mailOptions = {
                from: SENDER_EMAIL,
                to: recipientEmail,
                subject: 'Certificate of Participation | Trinity College of Engineering & Technology',
                text: `Dear ${participantName},

Thank you for your enthusiastic participation in the ${EVENT_NAME} held on ${EVENT_DATE} organized by Trinity College of Engineering and Technology, Peddapalli.

Please find attached your Certificate of Participation (${pdfFilename}).

We appreciate your innovative thinking and research efforts, and wish you continued success in your academic and professional endeavors.

Best regards,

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
            console.log(`Successfully sent certificate to: ${recipientEmail}`);

        } catch (err) {
            console.error(`Failed to process ${participantName}:`, err.message);
        } finally {
            // Cleanup temp files
            if (fs.existsSync(tempPptx)) fs.unlinkSync(tempPptx);
            if (fs.existsSync(pdfFilename)) fs.unlinkSync(pdfFilename);
        }
    }

    console.log('\nAll certificates processed and emailed!');
}

generateAndSendCertificates().catch(console.error);