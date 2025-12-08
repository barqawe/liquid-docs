import { Component, ChangeDetectorRef } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FileDropBox } from '../../shared/file-drop-box/file-drop-box';
import { FileConversionService, ConversionFormat } from '../../services/file-conversion.service';

@Component({
  selector: 'app-converting-page',
  imports: [CommonModule, FileDropBox],
  templateUrl: './converting-page.html',
  styleUrl: './converting-page.css',
})
export class ConvertingPage {
  selectedFile: File | null = null;
  selectedFormat: string = '';
  formats: ConversionFormat[] = [];
  formatsByCategory: Map<string, ConversionFormat[]> = new Map();
  compatibleFormats: ConversionFormat[] = [];
  compatibleFormatsByCategory: Map<string, ConversionFormat[]> = new Map();
  isConverting = false;
  conversionProgress = 0;
  convertedFileUrl: string | null = null;
  convertedFileName: string = '';
  errorMessage = '';

  constructor(
    private conversionService: FileConversionService,
    private cdr: ChangeDetectorRef
  ) {
    this.formats = this.conversionService.getFormats();
    this.formatsByCategory = this.conversionService.getFormatsByCategory();
  }

  onFileSelected(file: File): void {
    const validation = this.conversionService.validateFile(file);
    if (!validation.valid) {
      this.errorMessage = validation.error || 'Invalid file';
      return;
    }
    
    this.selectedFile = file;
    this.errorMessage = '';
    this.convertedFileUrl = null;
    this.selectedFormat = '';
    
    // Get only compatible formats for this file
    this.compatibleFormats = this.conversionService.getCompatibleFormats(file.name);
    this.compatibleFormatsByCategory = this.categorizeFormats(this.compatibleFormats);
  }

  onFormatSelect(formatId: string): void {
    this.selectedFormat = formatId;
  }

  async convertFile(): Promise<void> {
    if (!this.selectedFile || !this.selectedFormat) {
      this.errorMessage = 'Please select a file and target format';
      return;
    }

    this.isConverting = true;
    this.conversionProgress = 0;
    this.errorMessage = '';
    this.convertedFileUrl = null;
    this.cdr.detectChanges();

    // Animate progress
    const progressInterval = setInterval(() => {
      if (this.conversionProgress < 90) {
        this.conversionProgress += 15;
        this.cdr.detectChanges();
      }
    }, 100);

    try {
      console.log('Starting conversion...', this.selectedFile.name, 'to', this.selectedFormat);
      const result = await this.conversionService.convertFile(this.selectedFile, this.selectedFormat);
      console.log('Conversion result:', result);
      
      clearInterval(progressInterval);
      this.conversionProgress = 100;
      this.cdr.detectChanges();

      if (result.success) {
        this.convertedFileUrl = result.downloadUrl || null;
        this.convertedFileName = result.fileName || 'converted-file';
        console.log('Conversion successful:', this.convertedFileName);
        
        this.isConverting = false;
        this.cdr.detectChanges();
      } else {
        this.errorMessage = result.error || 'Conversion failed';
        this.isConverting = false;
        this.cdr.detectChanges();
        console.error('Conversion failed:', this.errorMessage);
      }
    } catch (error) {
      clearInterval(progressInterval);
      console.error('Conversion error:', error);
      this.errorMessage = 'An error occurred during conversion: ' + (error as Error).message;
      this.isConverting = false;
      this.cdr.detectChanges();
    }
  }

  downloadFile(): void {
    if (this.convertedFileUrl) {
      const link = document.createElement('a');
      link.href = this.convertedFileUrl;
      link.download = this.convertedFileName;
      link.click();
    }
  }

  reset(): void {
    this.selectedFile = null;
    this.selectedFormat = '';
    this.convertedFileUrl = null;
    this.errorMessage = '';
  }

  getFileSize(bytes: number): string {
    return this.conversionService.formatFileSize(bytes);
  }

  get categorizedFormats(): [string, ConversionFormat[]][] {
    return Array.from(this.compatibleFormatsByCategory.entries());
  }

  private categorizeFormats(formats: ConversionFormat[]): Map<string, ConversionFormat[]> {
    const categorized = new Map<string, ConversionFormat[]>();
    formats.forEach(format => {
      if (!categorized.has(format.category)) {
        categorized.set(format.category, []);
      }
      categorized.get(format.category)!.push(format);
    });
    return categorized;
  }
}
