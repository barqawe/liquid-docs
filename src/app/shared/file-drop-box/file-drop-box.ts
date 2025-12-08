import { Component, EventEmitter, Input, Output } from '@angular/core';
import { CommonModule } from '@angular/common';

@Component({
  selector: 'app-file-drop-box',
  imports: [CommonModule],
  templateUrl: './file-drop-box.html',
  styleUrl: './file-drop-box.css',
})
export class FileDropBox {
  @Input() acceptedTypes: string = '*';
  @Input() maxSize: number = 500 * 1024 * 1024; // 500MB default
  @Output() fileSelected = new EventEmitter<File>();
  
  isDragging = false;
  errorMessage = '';

  onDragOver(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    this.isDragging = true;
  }

  onDragLeave(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    this.isDragging = false;
  }

  onDrop(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    this.isDragging = false;
    this.errorMessage = '';

    const files = event.dataTransfer?.files;
    if (files && files.length > 0) {
      this.handleFile(files[0]);
    }
  }

  onFileSelected(event: Event): void {
    const input = event.target as HTMLInputElement;
    if (input.files && input.files.length > 0) {
      this.handleFile(input.files[0]);
    }
  }

  private handleFile(file: File): void {
    if (file.size > this.maxSize) {
      this.errorMessage = `File size exceeds ${this.maxSize / (1024 * 1024)}MB limit`;
      return;
    }
    this.fileSelected.emit(file);
  }
}
