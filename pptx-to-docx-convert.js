const { exec } = require('child_process');
const fs = require('fs');
const path = require('path');

/**
 * Convert PPTX to DOCX using LibreOffice or WPS Office
 * @param {string} pptxPath - Path to the PPTX file
 * @param {string} outputDir - Directory to save the converted DOCX file
 */
function pptxToDocx(pptxPath, outputDir) {
    const baseName = path.basename(pptxPath, '.pptx');
    const outputPath = path.join(outputDir, `${baseName}.docx`);

    // Try LibreOffice first
    try {
        exec(`soffice --headless --convert-to docx "${pptxPath}" --outdir "${outputDir}"`, (error, stdout, stderr) => {
            if (error) {
                throw error;
            }
            console.log(`Converted: ${pptxPath} using LibreOffice`);
        });
    } catch (error) {
        console.error(`LibreOffice error: ${error.message}`);
    }

    // Try WPS Office if LibreOffice fails
    try {
        exec(`wpsoffice --headless --convert-to docx "${pptxPath}" --outdir "${outputDir}"`, (error, stdout, stderr) => {
            if (!error) {
                console.log(`Converted: ${pptxPath} using WPS Office`);
            }
        });
    } catch (error) {
        console.error(`WPS Office error: ${error.message}`);
    }
}

/**
 * Process all PPTX files in a directory
 * @param {string} inputDir - Directory containing PPTX files
 * @param {string} outputDir - Directory to save DOCX files
 */
function processAllPptx(inputDir, outputDir) {
    if (!fs.existsSync(inputDir)) {
        console.error(`Input directory does not exist: ${inputDir}`);
        return;
    }

    const files = fs.readdirSync(inputDir);
    const pptxFiles = files.filter(file => file.toLowerCase().endsWith('.pptx'));

    console.log(`Found ${pptxFiles.length} PPTX file(s) in: ${inputDir}`);

    pptxFiles.forEach((file, index) => {
        const pptxPath = path.join(inputDir, file);
        
        if (fs.statSync(pptxPath).isFile()) {
            try {
                console.log(`\n[${index + 1}/${pptxFiles.length}] Processing: ${file}`);
                pptxToDocx(pptxPath, outputDir);
            } catch (error) {
                console.error(`Error converting ${file}:`, error.message);
            }
        }
    });
}

// Main execution
const inputDir = process.argv[2] || '.';
const outputDir = process.argv[3] || '.';

console.log('Converting PPTX to DOCX...\n');

processAllPptx(inputDir, outputDir);

console.log('\nConversion complete!');
