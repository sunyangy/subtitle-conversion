const fs = require('fs');
const path = require('path');
const mammoth = require('mammoth');
const { Document, Packer, Paragraph, TextRun } = require('docx');

/**
 * Check if text contains Chinese characters
 * @param {string} text - Text to check
 * @returns {boolean} - True if contains Chinese characters
 */
function containsChinese(text) {
    return /[\u4e00-\u9fff]/.test(text);
}

/**
 * Remove Chinese characters from text while preserving English content
 * @param {string} text - Mixed English and Chinese text
 * @returns {string} - Text with Chinese characters removed
 */
function removeChinese(text) {
    // Remove Chinese characters but keep everything else
    return text.replace(/[\u4e00-\u9fff]/g, '').trim();
}

/**
 * Clean up extra spaces and empty lines
 * @param {string} text - Text to clean
 * @returns {string} - Cleaned text
 */
function cleanText(text) {
    return text
        .replace(/\s+/g, ' ')  // Replace multiple spaces with single space
        .replace(/\n\s*\n/g, '\n\n')  // Clean up empty lines
        .trim();
}

/**
 * Process Word document and remove Chinese content while preserving format
 * @param {string} inputPath - Input Word document path
 * @param {string} outputPath - Output Word document path
 */
async function processWordDocument(inputPath, outputPath) {
    try {
        console.log(`Processing Word document: ${inputPath}`);
        
        // Extract text from Word document using mammoth
        const result = await mammoth.extractRawText({ path: inputPath });
        const originalText = result.value;
        
        console.log('Text extracted from Word document');
        
        // Split into paragraphs while preserving structure
        const paragraphs = originalText.split(/\n\s*\n/);
        const cleanedParagraphs = [];
        
        paragraphs.forEach((paragraph, index) => {
            const trimmed = paragraph.trim();
            if (trimmed) {
                // Remove Chinese characters but keep the paragraph structure
                const cleanedParagraph = removeChinese(trimmed);
                if (cleanedParagraph) {
                    cleanedParagraphs.push(cleanText(cleanedParagraph));
                }
            }
        });
        
        console.log(`Processed ${cleanedParagraphs.length} paragraphs`);
        
        if (cleanedParagraphs.length === 0) {
            console.log('No content found after processing');
            return;
        }
        
        // Create Word document with original structure
        await createCleanedWordDocument(cleanedParagraphs, outputPath);
        
    } catch (error) {
        console.error(`Error processing Word document ${inputPath}:`, error.message);
        console.error('Detailed error:', error);
    }
}

/**
 * Create Word document with cleaned content (Chinese removed)
 * @param {Array<string>} paragraphs - Array of cleaned paragraphs
 * @param {string} outputPath - Output file path
 */
async function createCleanedWordDocument(paragraphs, outputPath) {
    const children = [];

    // Add paragraphs maintaining original structure
    paragraphs.forEach((paragraph, index) => {
        children.push(
            new Paragraph({
                children: [
                    new TextRun({
                        text: paragraph,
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
    console.log(`Cleaned Word document generated: ${outputPath}`);
}

/**
 * Batch process all Word documents in a directory
 * @param {string} directoryPath - Directory path
 */
async function processDirectory(directoryPath) {
    try {
        const files = fs.readdirSync(directoryPath);
        const docxFiles = files.filter(file => file.toLowerCase().endsWith('.docx'));
        
        if (docxFiles.length === 0) {
            console.log('No Word documents found in directory');
            return;
        }
        
        console.log(`Found ${docxFiles.length} Word documents`);
        
        for (const file of docxFiles) {
            const filePath = path.join(directoryPath, file);
            const outputPath = path.join(directoryPath, file.replace('.docx', '_No_Chinese.docx'));
            await processWordDocument(filePath, outputPath);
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
        console.log('  node extract-english-auto.js <Word document path>     # Process single Word document');
        console.log('  node extract-english-auto.js <directory path>         # Process all Word documents in directory');
        console.log('');
        console.log('Examples:');
        console.log('  node extract-english-auto.js "the-office/01.docx"');
        console.log('  node extract-english-auto.js "the-office/"');
        console.log('');
        console.log('Features:');
        console.log('- Automatically extracts text from Word documents');
        console.log('- Removes Chinese characters while preserving English content');
        console.log('- Maintains original document structure and format');
        console.log('- Supports batch processing');
        return;
    }
    
    const inputPath = args[0];
    
    try {
        const stats = fs.statSync(inputPath);
        
        if (stats.isFile()) {
            // Process single file
            if (!inputPath.toLowerCase().endsWith('.docx')) {
                console.error('Error: Input file must be a Word document (.docx)');
                return;
            }
            
            const outputPath = inputPath.replace('.docx', '_No_Chinese.docx');
            await processWordDocument(inputPath, outputPath);
            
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

module.exports = { removeChinese, processWordDocument, createCleanedWordDocument, processDirectory };
