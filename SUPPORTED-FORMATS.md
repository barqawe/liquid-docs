# Supported File Formats - Client-Side Conversion

All conversions happen 100% in your browser - no external APIs, no server required!

## 📄 Documents

### Supported Formats:
- **PDF** - Portable Document Format
- **DOCX** - Microsoft Word (2007+)
- **DOC** - Microsoft Word (Legacy) ⚠️ Limited support
- **ODT** - OpenDocument Text
- **RTF** - Rich Text Format
- **TXT** - Plain Text
- **HTML** - Web Pages
- **MD** - Markdown

### Available Conversions:
- **PDF** → TXT, JPG, PNG
- **DOCX** → PDF, TXT, HTML, RTF
- **DOC/ODT/RTF** → PDF, TXT, HTML (limited - best effort)
- **TXT/MD/HTML** → PDF, DOCX (text-based), HTML

## 📊 Spreadsheets

### Supported Formats:
- **XLSX** - Microsoft Excel (2007+)
- **XLS** - Microsoft Excel (Legacy)
- **ODS** - OpenDocument Spreadsheet
- **CSV** - Comma-Separated Values

### Available Conversions:
- **XLSX** → CSV, HTML, TXT, PDF, XLS, ODS
- **XLS/ODS** → XLSX, CSV, HTML, TXT, PDF
- **CSV** → XLSX, HTML, XLS, ODS

## 📽️ Presentations

### Supported Formats:
- **PPTX** - Microsoft PowerPoint (2007+)
- **PPT** - Microsoft PowerPoint (Legacy) ⚠️ Limited support
- **ODP** - OpenDocument Presentation ⚠️ Limited support

### Available Conversions:
- **PPTX/PPT/ODP** → PDF, TXT (text extraction)

⚠️ Note: Presentation conversions extract text content only. Formatting, images, and slides layout are not preserved.

## 🖼️ Images

### Supported Formats:
- **JPG/JPEG** - JPEG Images
- **PNG** - Portable Network Graphics
- **GIF** - Graphics Interchange Format
- **WebP** - Modern Web Format
- **BMP** - Bitmap Images

### Available Conversions:
- **Any Image** → PDF, JPG, PNG, GIF, WebP, BMP

## ⚠️ Important Notes

### Full Support ✅
These formats work perfectly with full conversion:
- PDF, DOCX, XLSX, TXT, HTML, MD, CSV
- All image formats (JPG, PNG, GIF, WebP, BMP)

### Limited Support ⚙️
These formats have basic support (may not preserve all formatting):
- **DOC** - Old binary format, mammoth.js may not read all DOC files
- **RTF** - Basic RTF parsing, complex formatting may be lost
- **ODT/ODS/ODP** - OpenDocument formats, partial support via XLSX library
- **XLS** - Legacy Excel format, supported via XLSX library
- **PPT** - Legacy PowerPoint, very limited (text extraction only)

### Limitations
1. **Binary Office Formats (DOC, XLS, PPT)**: These are complex proprietary formats. For best results, save them as modern formats (DOCX, XLSX, PPTX) first.

2. **Text Extraction from PDF**: Works well for text-based PDFs. Scanned PDFs (images) won't extract text without OCR.

3. **DOCX Creation**: Creating proper DOCX files with formatting requires the `docx` library but is not fully implemented. Text-to-DOCX conversions are basic.

4. **Presentation Formats**: Only text extraction is supported. Slides, images, and formatting are not preserved.

## 🚀 How It Works

All conversions use client-side JavaScript libraries:
- **pdf-lib** - PDF creation and manipulation
- **pdfjs-dist** - PDF text extraction
- **jsPDF** - PDF generation from text/data
- **mammoth.js** - DOCX reading
- **xlsx** - Excel/spreadsheet handling (supports XLS, XLSX, ODS, CSV)
- **Canvas API** - Image format conversions

Everything runs in your browser - your files never leave your computer!

## 💡 Best Practices

1. For **best compatibility**, use modern formats (DOCX, XLSX, PPTX)
2. For **legacy files**, try converting to modern format first
3. For **complex documents**, some formatting may be lost - review the output
4. **Large files** may take longer to process client-side
5. **File size limit**: 10MB recommended for smooth performance
