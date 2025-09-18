# SRT to Word Converter

A Node.js script that converts SRT subtitle files to Word documents for learning purposes. This tool extracts subtitle text content while removing timestamps, making it perfect for language learning and content review.

## Features

- ✅ Parse SRT subtitle files
- ✅ Remove timestamps and extract clean text
- ✅ Generate formatted Word documents
- ✅ Support single file or batch processing
- ✅ English interface and documentation
- ✅ Numbered subtitle entries for easy reference

## Prerequisites

- Node.js (version 12 or higher)
- npm package manager

## Installation

1. Clone or download this repository
2. Navigate to the project directory
3. Install dependencies:

```bash
npm install
```

## Usage

### Process a Single SRT File

```bash
node srt-to-word.js "path/to/your/subtitle.srt"
```

**Example:**
```bash
node srt-to-word.js "The.Office.US.S01E01.Pilot.1080p.AMZN.WEB-DL.DD5.1.H.264-AJP69.srt"
```

### Process All SRT Files in a Directory

```bash
node srt-to-word.js "path/to/directory/"
```

**Example:**
```bash
node srt-to-word.js "/"
```

### Show Help Information

```bash
node srt-to-word.js
```

## Output

The script generates Word documents with the following format:

- **Document Title**: "Subtitle Learning Document"
- **Subtitle Count**: Total number of extracted subtitles
- **Content**: Numbered list of all subtitle texts (without timestamps)

**Output File Naming**: `[Original_Filename]_Learning_Document.docx`

## Example Output

When processing a file named `episode01.srt`, the script will:

1. Extract all subtitle text content
2. Remove timestamps and sequence numbers
3. Generate a Word document named `episode01_Learning_Document.docx`
4. Display processing information in the console:
