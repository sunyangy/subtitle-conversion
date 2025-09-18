const fs = require('fs');
const path = require('path');
const { Document, Packer, Paragraph, TextRun } = require('docx');

/**
 * Parse SRT file and extract subtitle text (remove timestamps)
 * @param {string} srtContent - SRT file content
 * @returns {Array<string>} Array of subtitle texts
 */
function parseSRT(srtContent) {
    const subtitles = [];
    const blocks = srtContent.trim().split(/\n\s*\n/);
    
    for (const block of blocks) {
        const lines = block.trim().split('\n');
        if (lines.length >= 3) {
            // First line is sequence number, second line is timestamp, third line and after are subtitle text
            const textLines = lines.slice(2);
            const subtitleText = textLines.join(' ').trim();
            if (subtitleText) {
                subtitles.push(subtitleText);
            }
        }
    }
    
    return subtitles;
}

/**
 * Convert subtitle texts to Word document
 * @param {Array<string>} subtitles - Array of subtitle texts
 * @param {string} outputPath - Output file path
 */
async function createWordDocument(subtitles, outputPath) {
    const children = [
        new Paragraph({
            children: [
                new TextRun({
                    text: "Subtitle Learning Document",
                    bold: true,
                    size: 32
                })
            ],
            alignment: "center",
            spacing: {
                after: 400
            }
        }),
        new Paragraph({
            children: [
                new TextRun({
                    text: `Total ${subtitles.length} subtitles`,
                    size: 24
                })
            ],
            alignment: "center",
            spacing: {
                after: 600
            }
        })
    ];

    // Add subtitle content
    subtitles.forEach((subtitle, index) => {
        children.push(
            new Paragraph({
                children: [
                    new TextRun({
                        text: `${index + 1}. ${subtitle}`,
                        size: 24
                    })
                ],
                spacing: {
                    after: 200,
                    before: 100
                }
            })
        );
    });

    const doc = new Document({
        sections: [{
            properties: {},
            children: children
        }]
    });

    // Generate Word document
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outputPath, buffer);
    console.log(`Word document generated: ${outputPath}`);
}

/**
 * Process a single SRT file
 * @param {string} srtFilePath - SRT file path
 */
async function processSRTFile(srtFilePath) {
    try {
        console.log(`Processing: ${srtFilePath}`);
        
        // Read SRT file
        const srtContent = fs.readFileSync(srtFilePath, 'utf8');
        
        // Parse subtitles
        const subtitles = parseSRT(srtContent);
        console.log(`Extracted ${subtitles.length} subtitles`);
        
        if (subtitles.length === 0) {
            console.log('Warning: No subtitle content extracted');
            return;
        }
        
        // Generate output filename
        const fileName = path.basename(srtFilePath, '.srt');
        const outputPath = path.join(path.dirname(srtFilePath), `${fileName}_Learning_Document.docx`);
        
        // Create Word document
        await createWordDocument(subtitles, outputPath);
        
    } catch (error) {
        console.error(`Error processing file ${srtFilePath}:`, error.message);
        console.error('Detailed error:', error);
    }
}

/**
 * Batch process all SRT files in a directory
 * @param {string} directoryPath - Directory path
 */
async function processDirectory(directoryPath) {
    try {
        const files = fs.readdirSync(directoryPath);
        const srtFiles = files.filter(file => file.toLowerCase().endsWith('.srt'));
        
        if (srtFiles.length === 0) {
            console.log('No SRT files found in directory');
            return;
        }
        
        console.log(`Found ${srtFiles.length} SRT files`);
        
        for (const file of srtFiles) {
            const filePath = path.join(directoryPath, file);
            await processSRTFile(filePath);
        }
        
    } catch (error) {
        console.error(`Error processing directory ${directoryPath}:`, error.message);
    }
}

// Main function
async function main() {
    const args = process.argv.slice(2);
    
    if (args.length === 0) {
        console.log('Usage:');
        console.log('  node srt-to-word.js <SRT file path>     # Process single file');
        console.log('  node srt-to-word.js <directory path>    # Process all SRT files in directory');
        return;
    }
    
    const inputPath = args[0];
    
    try {
        const stats = fs.statSync(inputPath);
        
        if (stats.isFile()) {
            // Process single file
            if (!inputPath.toLowerCase().endsWith('.srt')) {
                console.error('Error: Input file must be in SRT format');
                return;
            }
            await processSRTFile(inputPath);
        } else if (stats.isDirectory()) {
            // Process directory
            await processDirectory(inputPath);
        } else {
            console.error('Error: Input path must be a file or directory');
        }
        
    } catch (error) {
        console.error('Error:', error.message);
    }
}

// Run main function
if (require.main === module) {
    main().catch(console.error);
}

module.exports = { parseSRT, createWordDocument, processSRTFile, processDirectory };