const fs = require('fs');
const path = require('path');
const pptx = require('pptx');
const { Document } = require('docx');

/**
 * Convert a PPTX file to DOCX format
 * @param {string} pptxPath - Path to the PPTX file
 * @param {string} outputDir - Directory to save the converted DOCX file
 */
function pptxToDocx(pptxPath, outputDir) {
    // Create output directory if it doesn't exist
    if (!fs.existsSync(outputDir)) {
        fs.mkdirSync(outputDir, { recursive: true });
    }

    const baseName = path.basename(pptxPath, '.pptx');
    const outputPath = path.join(outputDir, `${baseName}.docx`);

    // Read the PPTX file
    const pptxData = fs.readFileSync(pptxPath);

    // Create a buffer and parse as PPTX
    const pptxDoc = new pptx.Pptx(pptxData.toString('binary'));

    // Get all slides and their content
    const slides = pptxDoc.getSlides();

    // Build document content
    const sections = slides.map((slide, index) => {
        const paragraph = new docx.Paragraph({
            text: `Slide ${index + 1}`,
            heading: docx.HeadingLevel.HEADING_1,
            children: [
                new docx.TextRun(slide.title || `Slide ${index + 1}`)
            ]
        });

        // Add bullet points for each shape/element on the slide
        const bulletPoints = slide.shapes.map(shape => {
            return new docx.TextRun(shape.text || '');
        });

        return new docx.Paragraph({
            children: bulletPoints.length > 0 ? bulletPoints : [new docx.TextRun(slide.title || '')]
        });
    });

    // Create the DOCX document
    const doc = new Document({
        sections: [
            {
                properties: {
                    page: {
                        orientation: docx.PageOrientation.LANDSCAPE
                    }
                },
                children: sections
            }
        ]
    });

    // Write the DOCX file
    const buffer = doc.convert();
    fs.writeFileSync(outputPath, buffer);

    console.log(`Converted: ${pptxPath} -> ${outputPath}`);
}

/**
 * Process all PPTX files in a directory
 * @param {string} inputDir - Directory containing PPTX files
 * @param {string} outputDir - Directory to save DOCX files
 */
function processAllPptx(inputDir, outputDir) {
    const files = fs.readdirSync(inputDir);
    const pptxFiles = files.filter(file => file.toLowerCase().endsWith('.pptx'));

    console.log(`Found ${pptxFiles.length} PPTX file(s) in: ${inputDir}`);

    pptxFiles.forEach(file => {
        const pptxPath = path.join(inputDir, file);
        
        if (fs.statSync(pptxPath).isFile()) {
            try {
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
