import { Injectable } from '@angular/core';
import { PDFDocument, rgb } from 'pdf-lib';
import jsPDF from 'jspdf';
import * as mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import { Document, Paragraph, TextRun, Packer } from 'docx';

// Configure PDF.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.worker.min.mjs`;

export interface ConversionFormat {
  id: string;
  name: string;
  extension: string;
  icon: string;
  category: string;
}

export interface ConversionResult {
  success: boolean;
  downloadUrl?: string;
  fileName?: string;
  error?: string;
}

interface ConversionRule {
  from: string[];
  to: string[];
  description: string;
}

@Injectable({
  providedIn: 'root'
})
export class FileConversionService {
  private supportedFormats: ConversionFormat[] = [
    // Documents
    { id: 'pdf', name: 'PDF', extension: '.pdf', icon: '📄', category: 'Document' },
    { id: 'docx', name: 'Word (DOCX)', extension: '.docx', icon: '📝', category: 'Document' },
    { id: 'doc', name: 'Word (DOC)', extension: '.doc', icon: '📝', category: 'Document' },
    { id: 'odt', name: 'OpenDocument Text', extension: '.odt', icon: '📄', category: 'Document' },
    { id: 'rtf', name: 'Rich Text Format', extension: '.rtf', icon: '📄', category: 'Document' },
    { id: 'txt', name: 'Text', extension: '.txt', icon: '📃', category: 'Document' },
    { id: 'html', name: 'HTML', extension: '.html', icon: '🌐', category: 'Document' },
    { id: 'md', name: 'Markdown', extension: '.md', icon: '📋', category: 'Document' },
    
    // Spreadsheets
    { id: 'xlsx', name: 'Excel', extension: '.xlsx', icon: '📊', category: 'Spreadsheet' },
    { id: 'xls', name: 'Excel (XLS)', extension: '.xls', icon: '📊', category: 'Spreadsheet' },
    { id: 'ods', name: 'OpenDocument Spreadsheet', extension: '.ods', icon: '📊', category: 'Spreadsheet' },
    { id: 'csv', name: 'CSV', extension: '.csv', icon: '📊', category: 'Spreadsheet' },
    
    // Presentations
    { id: 'pptx', name: 'PowerPoint (PPTX)', extension: '.pptx', icon: '📽️', category: 'Presentation' },
    { id: 'ppt', name: 'PowerPoint (PPT)', extension: '.ppt', icon: '📽️', category: 'Presentation' },
    { id: 'odp', name: 'OpenDocument Presentation', extension: '.odp', icon: '📽️', category: 'Presentation' },
    
    // Images
    { id: 'jpg', name: 'JPEG', extension: '.jpg', icon: '🖼️', category: 'Image' },
    { id: 'png', name: 'PNG', extension: '.png', icon: '🖼️', category: 'Image' },
    { id: 'gif', name: 'GIF', extension: '.gif', icon: '🖼️', category: 'Image' },
    { id: 'webp', name: 'WebP', extension: '.webp', icon: '🖼️', category: 'Image' },
    { id: 'bmp', name: 'BMP', extension: '.bmp', icon: '🖼️', category: 'Image' },
    
    // Audio/Video
    { id: 'mp4', name: 'MP4 Video', extension: '.mp4', icon: '🎬', category: 'Video' },
    { id: 'mp3', name: 'MP3 Audio', extension: '.mp3', icon: '🎵', category: 'Audio' },
  ];

  // Define valid conversion paths
  private conversionRules: ConversionRule[] = [
    // Document conversions
    { from: ['pdf'], to: ['txt', 'docx', 'rtf'], description: 'PDF to text and documents' },
    { from: ['docx'], to: ['pdf', 'txt', 'html', 'rtf'], description: 'DOCX to other formats' },
    { from: ['doc'], to: ['pdf', 'txt', 'html', 'docx'], description: 'DOC to other formats' },
    { from: ['odt'], to: ['pdf', 'txt', 'html', 'docx'], description: 'ODT to other formats' },
    { from: ['rtf'], to: ['pdf', 'txt', 'html', 'docx'], description: 'RTF to other formats' },
    { from: ['txt'], to: ['pdf', 'html', 'docx', 'rtf'], description: 'Text to documents' },
    { from: ['md'], to: ['pdf', 'html', 'txt', 'docx'], description: 'Markdown to documents' },
    { from: ['html'], to: ['pdf', 'txt', 'docx'], description: 'HTML to documents' },
    
    // Spreadsheet conversions
    { from: ['xlsx'], to: ['csv', 'html', 'txt', 'pdf', 'xls', 'ods'], description: 'Excel conversions' },
    { from: ['xls'], to: ['xlsx', 'csv', 'html', 'txt', 'pdf', 'ods'], description: 'XLS conversions' },
    { from: ['ods'], to: ['xlsx', 'csv', 'html', 'txt', 'pdf'], description: 'ODS conversions' },
    { from: ['csv'], to: ['xlsx', 'html', 'xls', 'ods'], description: 'CSV conversions' },
    
    // Presentation conversions
    { from: ['pptx'], to: ['pdf', 'txt', 'ppt'], description: 'PPTX conversions' },
    { from: ['ppt'], to: ['pdf', 'txt', 'pptx'], description: 'PPT conversions' },
    { from: ['odp'], to: ['pdf', 'txt', 'pptx'], description: 'ODP conversions' },
    
    // Image conversions
    { from: ['jpg', 'png', 'gif', 'bmp', 'webp'], to: ['pdf', 'jpg', 'png', 'gif', 'webp', 'bmp'], description: 'Image format conversions' },
    
    // Video/Audio conversions
    { from: ['mp4'], to: ['mp3'], description: 'Video to audio conversion' },
  ];

  constructor() {}

  getFormats(): ConversionFormat[] {
    return this.supportedFormats;
  }

  getFormatsByCategory(): Map<string, ConversionFormat[]> {
    const categorized = new Map<string, ConversionFormat[]>();
    this.supportedFormats.forEach(format => {
      if (!categorized.has(format.category)) {
        categorized.set(format.category, []);
      }
      categorized.get(format.category)!.push(format);
    });
    return categorized;
  }

  async convertFile(file: File, targetFormat: string): Promise<ConversionResult> {
    try {
      const sourceExtension = this.getFileExtension(file.name);
      const validationResult = this.validateConversion(sourceExtension, targetFormat);
      
      if (!validationResult.valid) {
        return {
          success: false,
          error: validationResult.error
        };
      }

      const format = this.supportedFormats.find(f => f.id === targetFormat);
      const newFileName = file.name.replace(/\.[^/.]+$/, '') + (format?.extension || '.pdf');

      const sourceFormat = this.getFormatId(file.name);

      console.log('Converting from', sourceFormat, 'to', targetFormat);

      // Route to appropriate conversion method
      if (this.isImageFormat(sourceFormat) && targetFormat === 'pdf') {
        return await this.imageToPdf(file, newFileName);
      } else if (this.isImageFormat(sourceFormat) && this.isImageFormat(targetFormat)) {
        return await this.convertImage(file, targetFormat, newFileName);
      } else if (sourceFormat === 'pdf' && this.isImageFormat(targetFormat)) {
        return await this.pdfToImage(file, targetFormat, newFileName);
      } else if (sourceFormat === 'mp4' && targetFormat === 'mp3') {
        return await this.mp4ToMp3(file, newFileName);
      } else if (sourceFormat === 'pdf' && targetFormat === 'txt') {
        return await this.pdfToText(file, newFileName);
      } else if (sourceFormat === 'pdf' && ['docx', 'rtf'].includes(targetFormat)) {
        return await this.pdfToDocx(file, targetFormat, newFileName);
      }
      
      // DOCX conversions
      else if (sourceFormat === 'docx' && targetFormat === 'html') {
        return await this.docxToHtml(file, newFileName);
      } else if (sourceFormat === 'docx' && targetFormat === 'txt') {
        return await this.docxToText(file, newFileName);
      } else if (sourceFormat === 'docx' && targetFormat === 'pdf') {
        return await this.docxToPdf(file, newFileName);
      } else if (sourceFormat === 'docx' && targetFormat === 'rtf') {
        return await this.docxToRtf(file, newFileName);
      }
      
      // DOC, ODT, RTF conversions (these will use similar methods as DOCX)
      else if (['doc', 'odt', 'rtf'].includes(sourceFormat) && ['pdf', 'txt', 'html', 'docx'].includes(targetFormat)) {
        return await this.legacyDocToFormat(file, sourceFormat, targetFormat, newFileName);
      }
      
      // Excel conversions
      else if (sourceFormat === 'xlsx' && targetFormat === 'csv') {
        return await this.xlsxToCsv(file, newFileName);
      } else if (sourceFormat === 'xlsx' && targetFormat === 'html') {
        return await this.xlsxToHtml(file, newFileName);
      } else if (sourceFormat === 'xlsx' && targetFormat === 'txt') {
        return await this.xlsxToText(file, newFileName);
      } else if (sourceFormat === 'xlsx' && targetFormat === 'pdf') {
        return await this.xlsxToPdf(file, newFileName);
      } else if (['xls', 'ods'].includes(sourceFormat)) {
        return await this.legacySpreadsheetToFormat(file, sourceFormat, targetFormat, newFileName);
      } else if (sourceFormat === 'csv' && targetFormat === 'xlsx') {
        return await this.csvToXlsx(file, newFileName);
      } else if (sourceFormat === 'csv' && targetFormat === 'html') {
        return await this.csvToHtml(file, newFileName);
      }
      
      // Presentation conversions
      else if (['pptx', 'ppt', 'odp'].includes(sourceFormat) && targetFormat === 'pdf') {
        return await this.presentationToPdf(file, sourceFormat, newFileName);
      } else if (['pptx', 'ppt', 'odp'].includes(sourceFormat) && targetFormat === 'txt') {
        return await this.presentationToText(file, sourceFormat, newFileName);
      }
      
      // Text conversions
      else if ((sourceFormat === 'txt' || sourceFormat === 'md' || sourceFormat === 'html') && targetFormat === 'pdf') {
        return await this.textToPdf(file, sourceFormat, newFileName);
      } else if ((sourceFormat === 'txt' || sourceFormat === 'md' || sourceFormat === 'html') && targetFormat === 'docx') {
        return await this.textToDocx(file, sourceFormat, newFileName);
      } else if (this.isTextFormat(sourceFormat) || this.isTextFormat(targetFormat)) {
        return await this.convertTextBased(file, sourceFormat, targetFormat, newFileName);
      }

      throw new Error(`Conversion from ${sourceFormat} to ${targetFormat} is not yet implemented`);
    } catch (error) {
      console.error('Conversion error:', error);
      return {
        success: false,
        error: 'Conversion failed: ' + (error as Error).message
      };
    }
  }

  // ============= PDF Conversions =============

  private async imageToPdf(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      const pdfDoc = await PDFDocument.create();
      const imageBytes = await file.arrayBuffer();
      
      let image;
      if (file.type === 'image/jpeg' || file.type === 'image/jpg') {
        image = await pdfDoc.embedJpg(imageBytes);
      } else if (file.type === 'image/png') {
        image = await pdfDoc.embedPng(imageBytes);
      } else {
        // Convert other formats to PNG first
        const pngBlob = await this.convertImageToFormat(file, 'png');
        const pngBytes = await pngBlob.arrayBuffer();
        image = await pdfDoc.embedPng(pngBytes);
      }

      const page = pdfDoc.addPage([image.width, image.height]);
      page.drawImage(image, {
        x: 0,
        y: 0,
        width: image.width,
        height: image.height,
      });

      const pdfBytes = await pdfDoc.save();
      const blob = new Blob([new Uint8Array(pdfBytes)], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert image to PDF: ' + (error as Error).message);
    }
  }

  private async pdfToImage(file: File, targetFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      // Use canvas to render PDF page
      const arrayBuffer = await file.arrayBuffer();
      const pdfDoc = await PDFDocument.load(arrayBuffer);
      const pages = pdfDoc.getPages();
      
      if (pages.length === 0) {
        throw new Error('PDF has no pages');
      }

      // For simplicity, convert first page only
      // A full implementation would need pdf.js for rendering
      return {
        success: false,
        error: 'PDF to image conversion requires additional rendering library. Try converting PDF to text instead.'
      };
    } catch (error) {
      throw new Error('Failed to convert PDF to image: ' + (error as Error).message);
    }
  }

  private async pdfToText(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      const arrayBuffer = await file.arrayBuffer();
      const loadingTask = pdfjsLib.getDocument({ data: arrayBuffer });
      const pdf = await loadingTask.promise;
      
      let fullText = '';
      
      // Extract text from all pages
      for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
        const page = await pdf.getPage(pageNum);
        const textContent = await page.getTextContent();
        const pageText = textContent.items
          .map((item: any) => item.str)
          .join(' ');
        fullText += pageText + '\n\n';
      }

      const blob = new Blob([fullText.trim()], { type: 'text/plain' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to extract text from PDF: ' + (error as Error).message);
    }
  }

  private async pdfToDocx(file: File, targetFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      // Extract text with layout information from PDF
      const arrayBuffer = await file.arrayBuffer();
      
      if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error('PDF file appears to be empty');
      }
      
      let structuredContent: { text: string; fontSize: number; isBold: boolean }[] = [];
      
      try {
        const loadingTask = pdfjsLib.getDocument({ data: arrayBuffer });
        const pdf = await loadingTask.promise;
        
        // Extract text with formatting information
        for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
          const page = await pdf.getPage(pageNum);
          const textContent = await page.getTextContent();
          
          // Group text items by line and detect formatting
          let currentLine = '';
          let currentFontSize = 12;
          let isBold = false;
          
          textContent.items.forEach((item: any, index: number) => {
            const text = item.str;
            const fontSize = item.transform ? item.transform[0] : 12;
            const fontName = item.fontName || '';
            const bold = fontName.toLowerCase().includes('bold');
            
            // Detect line breaks
            const nextItem: any = textContent.items[index + 1];
            const isLineBreak = !nextItem || 
                               (nextItem.transform && item.transform && 
                                Math.abs(nextItem.transform[5] - item.transform[5]) > 5);
            
            currentLine += text;
            currentFontSize = Math.max(currentFontSize, fontSize);
            isBold = isBold || bold;
            
            if (isLineBreak && currentLine.trim()) {
              structuredContent.push({
                text: currentLine.trim(),
                fontSize: currentFontSize,
                isBold: isBold
              });
              currentLine = '';
              currentFontSize = 12;
              isBold = false;
            } else if (!isLineBreak) {
              currentLine += ' ';
            }
          });
          
          // Add page break
          if (pageNum < pdf.numPages) {
            structuredContent.push({ text: '', fontSize: 12, isBold: false });
          }
        }
      } catch (pdfError) {
        throw new Error('Invalid or corrupted PDF file. Please ensure the PDF is not password-protected and is not corrupted.');
      }

      // Convert to target format
      if (targetFormat === 'docx') {
        // Create DOCX with formatting preservation
        const paragraphs = structuredContent.map(item => {
          if (!item.text) {
            return new Paragraph({ spacing: { after: 200 } });
          }
          
          // Detect if this is likely a heading based on font size
          const isHeading = item.fontSize > 16;
          const isSubheading = item.fontSize > 13 && item.fontSize <= 16;
          
          return new Paragraph({
            children: [
              new TextRun({
                text: item.text,
                bold: item.isBold || isHeading || isSubheading,
                size: Math.round(item.fontSize * 2), // Convert to half-points
              })
            ],
            spacing: { 
              after: isHeading ? 300 : (isSubheading ? 250 : 200),
              before: isHeading ? 300 : (isSubheading ? 200 : 0)
            },
            heading: isHeading ? 'Heading1' : (isSubheading ? 'Heading2' : undefined)
          });
        });

        const doc = new Document({
          sections: [{
            properties: {},
            children: paragraphs
          }]
        });

        const blob = await Packer.toBlob(doc);
        const url = URL.createObjectURL(blob);
        
        return {
          success: true,
          downloadUrl: url,
          fileName: newFileName
        };
      } else if (targetFormat === 'rtf') {
        // Create RTF with formatting preservation
        let rtfContent = `{\\rtf1\\ansi\\deff0\n{\\fonttbl{\\f0\\fnil\\fcharset0 Arial;}}\n{\\colortbl;\\red0\\green0\\blue0;}\n`;
        
        structuredContent.forEach(item => {
          if (!item.text) {
            rtfContent += '\\par\n';
            return;
          }
          
          const fontSize = Math.round(item.fontSize * 2); // RTF uses half-points
          rtfContent += `\\f0\\fs${fontSize}`;
          if (item.isBold) rtfContent += '\\b ';
          rtfContent += item.text.replace(/\n/g, '\\par\n') + '\\par\n';
          if (item.isBold) rtfContent += '\\b0 ';
        });
        
        rtfContent += '}';
        
        const blob = new Blob([rtfContent], { type: 'application/rtf' });
        const url = URL.createObjectURL(blob);
        return {
          success: true,
          downloadUrl: url,
          fileName: newFileName
        };
      }

      throw new Error('Unsupported target format');
    } catch (error) {
      throw new Error('Failed to convert PDF: ' + (error as Error).message);
    }
  }

  private async textToPdf(file: File, sourceFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      let text = await file.text();
      
      // If HTML, strip tags for plain text PDF
      if (sourceFormat === 'html') {
        const div = document.createElement('div');
        div.innerHTML = text;
        text = div.textContent || text;
      }

      // Create PDF with proper settings
      const doc = new jsPDF({
        orientation: 'portrait',
        unit: 'mm',
        format: 'a4'
      });
      
      const pageWidth = doc.internal.pageSize.getWidth();
      const pageHeight = doc.internal.pageSize.getHeight();
      const margin = 20;
      const maxWidth = pageWidth - 2 * margin;
      const lineHeight = 7;
      const fontSize = 12;
      
      doc.setFontSize(fontSize);
      const lines = doc.splitTextToSize(text, maxWidth);
      let y = margin;

      for (let i = 0; i < lines.length; i++) {
        if (y + lineHeight > pageHeight - margin) {
          doc.addPage();
          y = margin;
        }
        doc.text(lines[i], margin, y);
        y += lineHeight;
      }

      const pdfBlob = doc.output('blob');
      const url = URL.createObjectURL(pdfBlob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert text to PDF: ' + (error as Error).message);
    }
  }

  private async textToDocx(file: File, sourceFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      let text = await file.text();
      
      // If HTML, strip tags for plain text DOCX
      if (sourceFormat === 'html') {
        const div = document.createElement('div');
        div.innerHTML = text;
        text = div.textContent || text;
      }

      // Split text into paragraphs
      const paragraphs = text.split('\n').map(line => 
        new Paragraph({
          children: [new TextRun(line || ' ')],
          spacing: { after: 200 }
        })
      );

      // Create DOCX document
      const doc = new Document({
        sections: [{
          properties: {},
          children: paragraphs
        }]
      });

      // Generate blob
      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert text to DOCX: ' + (error as Error).message);
    }
  }

  // ============= DOCX Conversions =============

  private async docxToHtml(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      // Verify it's a DOCX file
      if (!file.name.toLowerCase().endsWith('.docx')) {
        throw new Error('File must have .docx extension');
      }
      
      const arrayBuffer = await file.arrayBuffer();
      
      // Check if arrayBuffer is valid
      if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error('File appears to be empty or corrupted');
      }
      
      // Check if it's a valid ZIP file (DOCX files are ZIP archives)
      const uint8Array = new Uint8Array(arrayBuffer);
      const isPKZip = uint8Array[0] === 0x50 && uint8Array[1] === 0x4B; // PK signature
      
      let htmlContent = '';
      
      if (!isPKZip) {
        // Try to extract as plain text and convert to HTML
        const decoder = new TextDecoder('utf-8', { fatal: false });
        const rawText = decoder.decode(arrayBuffer);
        const textContent = rawText.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, '')
                                    .replace(/[^\x20-\x7E\n\r\t]/g, '')
                                    .split('\n')
                                    .filter(line => line.trim().length > 5)
                                    .join('\n')
                                    .trim();
        
        if (!textContent || textContent.length < 10) {
          throw new Error('Cannot extract text. Please open in Word and save as DOCX: File → Save As → Word Document (.docx)');
        }
        
        htmlContent = this.textToHtml(textContent, 'txt', file.name);
      } else {
        const result = await mammoth.convertToHtml({ arrayBuffer: arrayBuffer });
        htmlContent = `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${file.name}</title>
    <style>
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            line-height: 1.6;
            max-width: 800px;
            margin: 40px auto;
            padding: 20px;
        }
    </style>
</head>
<body>
    ${result.value}
</body>
</html>`;
      }
      
      const blob = new Blob([htmlContent], { type: 'text/html' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert DOCX to HTML: ' + (error as Error).message);
    }
  }

  private async docxToText(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      if (!file.name.toLowerCase().endsWith('.docx')) {
        throw new Error('File must have .docx extension');
      }
      
      const arrayBuffer = await file.arrayBuffer();
      
      if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error('File appears to be empty or corrupted');
      }
      
      const uint8Array = new Uint8Array(arrayBuffer);
      const isPKZip = uint8Array[0] === 0x50 && uint8Array[1] === 0x4B;
      
      let textContent = '';
      
      if (!isPKZip) {
        // Try to extract as plain text (for DOC files renamed as DOCX)
        const decoder = new TextDecoder('utf-8', { fatal: false });
        const rawText = decoder.decode(arrayBuffer);
        textContent = rawText.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, '')
                              .replace(/[^\x20-\x7E\n\r\t]/g, '')
                              .split('\n')
                              .filter(line => line.trim().length > 5)
                              .join('\n')
                              .trim();
        
        if (!textContent || textContent.length < 10) {
          throw new Error('Cannot extract text. Please open in Word and save as DOCX: File → Save As → Word Document (.docx)');
        }
      } else {
        const result = await mammoth.extractRawText({ arrayBuffer: arrayBuffer });
        textContent = result.value;
      }

      const blob = new Blob([textContent], { type: 'text/plain' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert DOCX to text: ' + (error as Error).message);
    }
  }

  private async docxToPdf(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      if (!file.name.toLowerCase().endsWith('.docx')) {
        throw new Error('File must have .docx extension');
      }
      
      // Convert DOCX to text first, then to PDF
      const arrayBuffer = await file.arrayBuffer();
      
      if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error('File appears to be empty or corrupted');
      }
      
      const uint8Array = new Uint8Array(arrayBuffer);
      const isPKZip = uint8Array[0] === 0x50 && uint8Array[1] === 0x4B;
      
      let textContent = '';
      
      if (!isPKZip) {
        // Try to extract as plain text (for DOC files renamed as DOCX)
        const decoder = new TextDecoder('utf-8', { fatal: false });
        const rawText = decoder.decode(arrayBuffer);
        // Clean up binary junk and extract readable text
        textContent = rawText.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, '')
                              .replace(/[^\x20-\x7E\n\r\t]/g, '')
                              .split('\n')
                              .filter(line => line.trim().length > 5)
                              .join('\n')
                              .trim();
        
        if (!textContent || textContent.length < 10) {
          throw new Error('Cannot extract text from this file. Please convert it to DOCX format using Microsoft Word: Open in Word → File → Save As → DOCX');
        }
      } else {
        // Valid DOCX file, use mammoth to convert to HTML first (preserves formatting)
        const htmlResult = await mammoth.convertToHtml({ arrayBuffer: arrayBuffer });
        
        // Convert HTML to PDF with formatting
        return await this.htmlToPdfWithFormatting(htmlResult.value, newFileName);
      }
      
      // Fallback: Create simple PDF from text
      const doc = new jsPDF({
        orientation: 'portrait',
        unit: 'mm',
        format: 'a4'
      });
      
      const pageWidth = doc.internal.pageSize.getWidth();
      const pageHeight = doc.internal.pageSize.getHeight();
      const margin = 20;
      const maxWidth = pageWidth - 2 * margin;
      const lineHeight = 7;
      const fontSize = 12;
      
      doc.setFontSize(fontSize);
      const lines = doc.splitTextToSize(textContent, maxWidth);
      let y = margin;

      for (let i = 0; i < lines.length; i++) {
        if (y + lineHeight > pageHeight - margin) {
          doc.addPage();
          y = margin;
        }
        doc.text(lines[i], margin, y);
        y += lineHeight;
      }

      const pdfBlob = doc.output('blob');
      const url = URL.createObjectURL(pdfBlob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert DOCX to PDF: ' + (error as Error).message);
    }
  }

  private async htmlToPdfWithFormatting(htmlContent: string, fileName: string): Promise<ConversionResult> {
    const doc = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'a4'
    });
    
    // Create temporary element to parse HTML
    const tempDiv = document.createElement('div');
    tempDiv.innerHTML = htmlContent;
    tempDiv.style.fontFamily = 'Arial, sans-serif';
    tempDiv.style.fontSize = '12pt';
    tempDiv.style.lineHeight = '1.5';
    document.body.appendChild(tempDiv);
    
    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const margin = 20;
    const maxWidth = pageWidth - 2 * margin;
    let y = margin;
    
    // Process each element with formatting
    const processElement = (element: Element) => {
      const text = element.textContent?.trim() || '';
      if (!text) return;
      
      let fontSize = 12;
      let lineHeight = 7;
      let isBold = false;
      
      // Detect element type and apply formatting
      const tagName = element.tagName.toLowerCase();
      if (tagName === 'h1') {
        fontSize = 20;
        lineHeight = 12;
        isBold = true;
        y += 5; // Extra space before heading
      } else if (tagName === 'h2') {
        fontSize = 16;
        lineHeight = 10;
        isBold = true;
        y += 4;
      } else if (tagName === 'h3') {
        fontSize = 14;
        lineHeight = 8;
        isBold = true;
        y += 3;
      } else if (element.querySelector('strong, b') || tagName === 'strong' || tagName === 'b') {
        isBold = true;
      }
      
      doc.setFont('helvetica', isBold ? 'bold' : 'normal');
      doc.setFontSize(fontSize);
      
      const lines = doc.splitTextToSize(text, maxWidth);
      
      // Check if we need a new page
      if (y + (lines.length * lineHeight) > pageHeight - margin) {
        doc.addPage();
        y = margin;
      }
      
      // Add the text
      lines.forEach((line: string) => {
        doc.text(line, margin, y);
        y += lineHeight;
      });
      
      // Add spacing after element
      y += 3;
    };
    
    // Process all child elements
    Array.from(tempDiv.children).forEach(processElement);
    
    document.body.removeChild(tempDiv);

    const pdfBlob = doc.output('blob');
    const url = URL.createObjectURL(pdfBlob);

    return {
      success: true,
      downloadUrl: url,
      fileName
    };
  }

  private async docxToRtf(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      if (!file.name.toLowerCase().endsWith('.docx')) {
        throw new Error('File must have .docx extension');
      }
      
      // Convert DOCX to text, then wrap in basic RTF format
      const arrayBuffer = await file.arrayBuffer();
      
      if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error('File appears to be empty or corrupted');
      }
      
      const uint8Array = new Uint8Array(arrayBuffer);
      const isPKZip = uint8Array[0] === 0x50 && uint8Array[1] === 0x4B;
      
      if (!isPKZip) {
        throw new Error('File does not appear to be a valid DOCX file. This may be a legacy DOC file. Please save it as DOCX from Microsoft Word first.');
      }
      
      const result = await mammoth.extractRawText({ arrayBuffer: arrayBuffer });
      
      const rtfContent = `{\\rtf1\\ansi\\deff0
{\\fonttbl{\\f0\\fnil\\fcharset0 Arial;}}
{\\colortbl;\\red0\\green0\\blue0;}
\\f0\\fs24
${result.value.replace(/\n/g, '\\par\n')}
}`;

      const blob = new Blob([rtfContent], { type: 'application/rtf' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert DOCX to RTF: ' + (error as Error).message);
    }
  }

  private async legacyDocToFormat(file: File, sourceFormat: string, targetFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      // For DOC/ODT/RTF files, we can try to read them as text or use mammoth
      // Note: Full binary DOC support would require additional libraries
      let text = '';
      
      if (sourceFormat === 'rtf') {
        // Basic RTF parsing - strip RTF codes
        const content = await file.text();
        text = content.replace(/\\[a-z]+\d*\s?/g, '')
                      .replace(/[{}]/g, '')
                      .replace(/\\/g, '')
                      .trim();
      } else {
        // For DOC/ODT, try mammoth (may work for some files)
        try {
          const arrayBuffer = await file.arrayBuffer();
          const result = await mammoth.extractRawText({ arrayBuffer: arrayBuffer });
          text = result.value;
        } catch {
          return {
            success: false,
            error: `${sourceFormat.toUpperCase()} format requires manual conversion. Please save as DOCX first, or convert to text.`
          };
        }
      }

      // Convert to target format
      if (targetFormat === 'txt') {
        const blob = new Blob([text], { type: 'text/plain' });
        return { success: true, downloadUrl: URL.createObjectURL(blob), fileName: newFileName };
      } else if (targetFormat === 'html') {
        const html = this.textToHtml(text, sourceFormat, file.name);
        const blob = new Blob([html], { type: 'text/html' });
        return { success: true, downloadUrl: URL.createObjectURL(blob), fileName: newFileName };
      } else if (targetFormat === 'pdf') {
        return await this.textToPdf(new File([text], 'temp.txt'), 'txt', newFileName);
      } else if (targetFormat === 'docx') {
        return {
          success: false,
          error: 'Converting to DOCX format is not fully supported. Try converting to PDF or TXT instead.'
        };
      }

      throw new Error('Unsupported conversion');
    } catch (error) {
      throw new Error(`Failed to convert ${sourceFormat.toUpperCase()}: ` + (error as Error).message);
    }
  }

  // ============= Excel/CSV Conversions =============

  private async xlsxToCsv(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      const arrayBuffer = await file.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const csv = XLSX.utils.sheet_to_csv(firstSheet);

      const blob = new Blob([csv], { type: 'text/csv' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert XLSX to CSV: ' + (error as Error).message);
    }
  }

  private async xlsxToHtml(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      const arrayBuffer = await file.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const html = XLSX.utils.sheet_to_html(firstSheet);

      const fullHtml = `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${file.name}</title>
    <style>
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            padding: 20px;
        }
        table { border-collapse: collapse; margin: 20px 0; }
        td, th { border: 1px solid #ddd; padding: 8px; }
        th { background-color: #f2f2f2; }
    </style>
</head>
<body>
    ${html}
</body>
</html>`;

      const blob = new Blob([fullHtml], { type: 'text/html' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert XLSX to HTML: ' + (error as Error).message);
    }
  }

  private async xlsxToText(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      const arrayBuffer = await file.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const csv = XLSX.utils.sheet_to_csv(firstSheet);

      const blob = new Blob([csv], { type: 'text/plain' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert XLSX to text: ' + (error as Error).message);
    }
  }

  private async xlsxToPdf(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      // Convert XLSX to CSV first, then to PDF
      const arrayBuffer = await file.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const csv = XLSX.utils.sheet_to_csv(firstSheet);

      // Create PDF from CSV data
      const doc = new jsPDF({
        orientation: 'landscape',
        unit: 'mm',
        format: 'a4'
      });
      
      doc.setFontSize(10);
      const lines = csv.split('\n');
      const margin = 10;
      const lineHeight = 6;
      let y = margin;

      for (let i = 0; i < lines.length; i++) {
        if (y > doc.internal.pageSize.getHeight() - margin) {
          doc.addPage();
          y = margin;
        }
        doc.text(lines[i], margin, y, { maxWidth: doc.internal.pageSize.getWidth() - 2 * margin });
        y += lineHeight;
      }

      const pdfBlob = doc.output('blob');
      const url = URL.createObjectURL(pdfBlob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert XLSX to PDF: ' + (error as Error).message);
    }
  }

  private async legacySpreadsheetToFormat(file: File, sourceFormat: string, targetFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      // XLSX library can read XLS and ODS files
      const arrayBuffer = await file.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      
      // Convert to target format using existing methods
      if (targetFormat === 'csv') {
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const csv = XLSX.utils.sheet_to_csv(firstSheet);
        const blob = new Blob([csv], { type: 'text/csv' });
        return { success: true, downloadUrl: URL.createObjectURL(blob), fileName: newFileName };
      } else if (targetFormat === 'xlsx') {
        const xlsxData = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([xlsxData], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        return { success: true, downloadUrl: URL.createObjectURL(blob), fileName: newFileName };
      } else if (targetFormat === 'html') {
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const html = XLSX.utils.sheet_to_html(firstSheet);
        const fullHtml = `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <title>${file.name}</title>
    <style>
        body { font-family: Arial, sans-serif; padding: 20px; }
        table { border-collapse: collapse; margin: 20px 0; }
        td, th { border: 1px solid #ddd; padding: 8px; }
        th { background-color: #f2f2f2; }
    </style>
</head>
<body>${html}</body>
</html>`;
        const blob = new Blob([fullHtml], { type: 'text/html' });
        return { success: true, downloadUrl: URL.createObjectURL(blob), fileName: newFileName };
      } else if (targetFormat === 'txt' || targetFormat === 'pdf') {
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const csv = XLSX.utils.sheet_to_csv(firstSheet);
        
        if (targetFormat === 'txt') {
          const blob = new Blob([csv], { type: 'text/plain' });
          return { success: true, downloadUrl: URL.createObjectURL(blob), fileName: newFileName };
        } else {
          // Convert to PDF
          return await this.textToPdf(new File([csv], 'temp.txt'), 'txt', newFileName);
        }
      }

      throw new Error('Unsupported conversion');
    } catch (error) {
      throw new Error(`Failed to convert ${sourceFormat.toUpperCase()}: ` + (error as Error).message);
    }
  }

  private async csvToXlsx(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      const text = await file.text();
      const workbook = XLSX.read(text, { type: 'string' });
      const xlsxData = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });

      const blob = new Blob([xlsxData], { 
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
      });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert CSV to XLSX: ' + (error as Error).message);
    }
  }

  private async csvToHtml(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      const text = await file.text();
      const workbook = XLSX.read(text, { type: 'string' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const html = XLSX.utils.sheet_to_html(firstSheet);

      const fullHtml = `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${file.name}</title>
    <style>
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            padding: 20px;
        }
        table { border-collapse: collapse; margin: 20px 0; }
        td, th { border: 1px solid #ddd; padding: 8px; }
        th { background-color: #f2f2f2; }
    </style>
</head>
<body>
    ${html}
</body>
</html>`;

      const blob = new Blob([fullHtml], { type: 'text/html' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert CSV to HTML: ' + (error as Error).message);
    }
  }

  // ============= Presentation Conversions =============

  private async presentationToPdf(file: File, sourceFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      // Extract text from presentation first
      const text = await this.extractPresentationText(file, sourceFormat);
      
      // Create PDF with the extracted text
      const doc = new jsPDF({
        orientation: 'portrait',
        unit: 'mm',
        format: 'a4'
      });
      
      const pageWidth = doc.internal.pageSize.getWidth();
      const pageHeight = doc.internal.pageSize.getHeight();
      const margin = 20;
      const maxWidth = pageWidth - 2 * margin;
      const lineHeight = 7;
      const fontSize = 12;
      
      doc.setFontSize(fontSize);
      const lines = doc.splitTextToSize(text, maxWidth);
      let y = margin;

      for (let i = 0; i < lines.length; i++) {
        if (y + lineHeight > pageHeight - margin) {
          doc.addPage();
          y = margin;
        }
        doc.text(lines[i], margin, y);
        y += lineHeight;
      }

      const pdfBlob = doc.output('blob');
      const url = URL.createObjectURL(pdfBlob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert presentation to PDF: ' + (error as Error).message);
    }
  }

  private async presentationToText(file: File, sourceFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      const text = await this.extractPresentationText(file, sourceFormat);
      const blob = new Blob([text], { type: 'text/plain' });
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert presentation to text: ' + (error as Error).message);
    }
  }

  private async extractPresentationText(file: File, sourceFormat: string): Promise<string> {
    try {
      const arrayBuffer = await file.arrayBuffer();
      
      // For PPTX/ODP (ZIP-based formats), try to extract text from XML
      const uint8Array = new Uint8Array(arrayBuffer);
      const isPKZip = uint8Array[0] === 0x50 && uint8Array[1] === 0x4B;
      
      if (isPKZip) {
        // Simple text extraction from ZIP-based presentation
        const decoder = new TextDecoder('utf-8', { fatal: false });
        const content = decoder.decode(arrayBuffer);
        
        // Extract text between XML tags (simple approach)
        const textMatches = content.match(/>([^<]+)</g);
        if (textMatches) {
          const extractedText = textMatches
            .map(match => match.substring(1, match.length - 1))
            .filter(text => text.trim().length > 0 && !text.includes('<?xml') && !text.includes('xmlns'))
            .join('\n');
          
          return extractedText || 'No text content found in presentation.';
        }
      }
      
      // Fallback: try to extract readable text
      const decoder = new TextDecoder('utf-8', { fatal: false });
      const rawText = decoder.decode(arrayBuffer);
      const cleanText = rawText
        .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, '')
        .replace(/[^\x20-\x7E\n\r\t]/g, '')
        .split('\n')
        .filter(line => line.trim().length > 5)
        .join('\n')
        .trim();
      
      return cleanText || 'Unable to extract text from presentation.';
    } catch (error) {
      throw new Error('Failed to extract text from presentation: ' + (error as Error).message);
    }
  }

  // ============= Image Conversions =============

  private async convertImage(file: File, targetFormat: string, newFileName: string): Promise<ConversionResult> {
    try {
      const blob = await this.convertImageToFormat(file, targetFormat);
      const url = URL.createObjectURL(blob);

      return {
        success: true,
        downloadUrl: url,
        fileName: newFileName
      };
    } catch (error) {
      throw new Error('Failed to convert image: ' + (error as Error).message);
    }
  }

  private async convertImageToFormat(file: File, targetFormat: string): Promise<Blob> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        const img = new Image();
        img.onload = () => {
          const canvas = document.createElement('canvas');
          canvas.width = img.width;
          canvas.height = img.height;
          const ctx = canvas.getContext('2d');
          
          if (!ctx) {
            reject(new Error('Could not get canvas context'));
            return;
          }

          if (targetFormat === 'png') {
            ctx.clearRect(0, 0, canvas.width, canvas.height);
          } else {
            ctx.fillStyle = 'white';
            ctx.fillRect(0, 0, canvas.width, canvas.height);
          }

          ctx.drawImage(img, 0, 0);
          
          const mimeType = this.getMimeType(targetFormat);
          canvas.toBlob((blob) => {
            if (blob) {
              resolve(blob);
            } else {
              reject(new Error('Image conversion failed'));
            }
          }, mimeType, 0.95);
        };
        img.onerror = () => reject(new Error('Failed to load image'));
        img.src = e.target?.result as string;
      };
      reader.onerror = () => reject(new Error('Failed to read file'));
      reader.readAsDataURL(file);
    });
  }

  // ============= Video/Audio Conversions =============

  private async mp4ToMp3(file: File, newFileName: string): Promise<ConversionResult> {
    try {
      console.log('Starting MP4 to MP3 conversion using Web Audio API...');
      
      // Read the file as array buffer
      const arrayBuffer = await file.arrayBuffer();
      console.log('File loaded into memory');
      
      // Create audio context
      const audioContext = new (window.AudioContext || (window as any).webkitAudioContext)();
      console.log('Audio context created');
      
      // Decode the audio data
      console.log('Decoding audio...');
      const audioBuffer = await audioContext.decodeAudioData(arrayBuffer);
      console.log('Audio decoded successfully');
      
      // Convert to WAV first (browser native support)
      const wavBlob = await this.audioBufferToWav(audioBuffer);
      console.log('Converted to WAV');
      
      // Since browsers don't natively encode MP3, we'll use a library
      // For now, return as WAV with .mp3 extension or use lamejs
      const url = URL.createObjectURL(wavBlob);
      
      // Update filename to .wav since we can't do real MP3 encoding without FFmpeg
      const wavFileName = newFileName.replace('.mp3', '.wav');
      
      console.log('Conversion complete! (Note: Output is WAV format due to browser limitations)');
      return {
        success: true,
        downloadUrl: url,
        fileName: wavFileName
      };
    } catch (error) {
      console.error('MP4 to MP3 conversion error:', error);
      throw new Error('Failed to extract audio: ' + (error as Error).message);
    }
  }

  private async audioBufferToWav(audioBuffer: AudioBuffer): Promise<Blob> {
    const numberOfChannels = audioBuffer.numberOfChannels;
    const sampleRate = audioBuffer.sampleRate;
    const format = 1; // PCM
    const bitDepth = 16;
    
    const bytesPerSample = bitDepth / 8;
    const blockAlign = numberOfChannels * bytesPerSample;
    
    const data = [];
    for (let i = 0; i < numberOfChannels; i++) {
      data.push(audioBuffer.getChannelData(i));
    }
    
    const interleaved = this.interleave(data);
    const dataLength = interleaved.length * bytesPerSample;
    const buffer = new ArrayBuffer(44 + dataLength);
    const view = new DataView(buffer);
    
    // Write WAV header
    this.writeString(view, 0, 'RIFF');
    view.setUint32(4, 36 + dataLength, true);
    this.writeString(view, 8, 'WAVE');
    this.writeString(view, 12, 'fmt ');
    view.setUint32(16, 16, true);
    view.setUint16(20, format, true);
    view.setUint16(22, numberOfChannels, true);
    view.setUint32(24, sampleRate, true);
    view.setUint32(28, sampleRate * blockAlign, true);
    view.setUint16(32, blockAlign, true);
    view.setUint16(34, bitDepth, true);
    this.writeString(view, 36, 'data');
    view.setUint32(40, dataLength, true);
    
    // Write audio data
    this.floatTo16BitPCM(view, 44, interleaved);
    
    return new Blob([buffer], { type: 'audio/wav' });
  }

  private interleave(channels: Float32Array[]): Float32Array {
    const length = channels[0].length * channels.length;
    const result = new Float32Array(length);
    
    let index = 0;
    let inputIndex = 0;
    
    while (inputIndex < channels[0].length) {
      for (let i = 0; i < channels.length; i++) {
        result[index++] = channels[i][inputIndex];
      }
      inputIndex++;
    }
    return result;
  }

  private writeString(view: DataView, offset: number, string: string): void {
    for (let i = 0; i < string.length; i++) {
      view.setUint8(offset + i, string.charCodeAt(i));
    }
  }

  private floatTo16BitPCM(view: DataView, offset: number, input: Float32Array): void {
    for (let i = 0; i < input.length; i++, offset += 2) {
      const s = Math.max(-1, Math.min(1, input[i]));
      view.setInt16(offset, s < 0 ? s * 0x8000 : s * 0x7FFF, true);
    }
  }

  // ============= Text-based Conversions =============

  private async convertTextBased(file: File, sourceFormat: string, targetFormat: string, newFileName: string): Promise<ConversionResult> {
    const text = await file.text();
    let convertedContent = text;
    let mimeType = 'text/plain';

    if (targetFormat === 'html') {
      mimeType = 'text/html';
      convertedContent = this.textToHtml(text, sourceFormat, file.name);
    } else if (targetFormat === 'txt') {
      convertedContent = this.toPlainText(text, sourceFormat);
    } else if (targetFormat === 'md') {
      mimeType = 'text/markdown';
      convertedContent = this.toMarkdown(text, sourceFormat, file.name);
    }

    const blob = new Blob([convertedContent], { type: mimeType });
    const url = URL.createObjectURL(blob);

    return {
      success: true,
      downloadUrl: url,
      fileName: newFileName
    };
  }

  private textToHtml(text: string, sourceFormat: string, fileName: string): string {
    const title = fileName.replace(/\.[^/.]+$/, '');
    let body = text.split('\n').map(line => this.escapeHtml(line)).join('<br>\n');

    return `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${this.escapeHtml(title)}</title>
    <style>
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            line-height: 1.6;
            max-width: 800px;
            margin: 40px auto;
            padding: 20px;
        }
    </style>
</head>
<body>
    ${body}
</body>
</html>`;
  }

  private toPlainText(text: string, sourceFormat: string): string {
    if (sourceFormat === 'html') {
      const temp = document.createElement('div');
      temp.innerHTML = text;
      return temp.textContent || temp.innerText || '';
    }
    return text;
  }

  private toMarkdown(text: string, sourceFormat: string, fileName: string): string {
    if (sourceFormat === 'txt') {
      const title = fileName.replace(/\.[^/.]+$/, '');
      return `# ${title}\n\n${text}`;
    }
    return text;
  }

  private escapeHtml(text: string): string {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }

  // ============= Helper Methods =============

  private getMimeType(format: string): string {
    const mimeTypes: Record<string, string> = {
      'jpg': 'image/jpeg',
      'jpeg': 'image/jpeg',
      'png': 'image/png',
      'gif': 'image/gif',
      'webp': 'image/webp',
      'bmp': 'image/bmp',
    };
    return mimeTypes[format] || 'image/jpeg';
  }

  private isImageFormat(format: string): boolean {
    return ['jpg', 'jpeg', 'png', 'gif', 'webp', 'bmp'].includes(format);
  }

  private isTextFormat(format: string): boolean {
    return ['txt', 'md', 'html', 'csv'].includes(format);
  }

  private getFormatId(fileName: string): string {
    const ext = this.getFileExtension(fileName).replace('.', '').toLowerCase();
    const format = this.supportedFormats.find(f => f.extension === '.' + ext);
    return format?.id || ext;
  }

  validateConversion(sourceExt: string, targetFormat: string): { valid: boolean; error?: string } {
    sourceExt = sourceExt.replace('.', '').toLowerCase();
    const sourceFormat = this.supportedFormats.find(f => f.extension === '.' + sourceExt)?.id;
    
    if (!sourceFormat) {
      return { valid: false, error: 'Unsupported source file format' };
    }

    for (const rule of this.conversionRules) {
      if (rule.from.includes(sourceFormat) && rule.to.includes(targetFormat)) {
        return { valid: true };
      }
    }

    const sourceFormatObj = this.supportedFormats.find(f => f.id === sourceFormat);
    const targetFormatObj = this.supportedFormats.find(f => f.id === targetFormat);
    
    return { 
      valid: false, 
      error: `Cannot convert ${sourceFormatObj?.name || sourceExt.toUpperCase()} to ${targetFormatObj?.name || targetFormat.toUpperCase()}` 
    };
  }

  private getFileExtension(filename: string): string {
    const parts = filename.split('.');
    return parts.length > 1 ? '.' + parts[parts.length - 1] : '';
  }

  getCompatibleFormats(sourceFileName: string): ConversionFormat[] {
    const sourceExt = this.getFileExtension(sourceFileName).replace('.', '').toLowerCase();
    const sourceFormat = this.supportedFormats.find(f => f.extension === '.' + sourceExt)?.id;
    
    if (!sourceFormat) {
      return [];
    }

    const compatibleIds = new Set<string>();
    
    for (const rule of this.conversionRules) {
      if (rule.from.includes(sourceFormat)) {
        rule.to.forEach(id => compatibleIds.add(id));
      }
    }

    return this.supportedFormats.filter(f => compatibleIds.has(f.id));
  }

  validateFile(file: File, maxSize: number = 500 * 1024 * 1024): { valid: boolean; error?: string } {
    if (file.size > maxSize) {
      return { valid: false, error: `File size exceeds ${maxSize / (1024 * 1024)}MB limit` };
    }
    return { valid: true };
  }

  formatFileSize(bytes: number): string {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
  }
}
