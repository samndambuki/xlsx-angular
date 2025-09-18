import { CommonModule } from '@angular/common';
import { Component } from '@angular/core';
import * as XLSX from 'xlsx';

@Component({
  selector: 'app-excel-editor',
  imports: [CommonModule],
  templateUrl: './excel-editor.component.html',
  styleUrl: './excel-editor.component.sass',
})
export class ExcelEditorComponent {
  data: any[][] = [];
  workbook?: XLSX.WorkBook;
  sheetName: string = '';
  onFileChange(event: Event) {
    const input = event.target as HTMLInputElement;
    if (!input.files || input.files.length === 0) return;
    const file = input.files[0];
    const reader = new FileReader();
    reader.onload = (e: ProgressEvent<FileReader>) => {
      const bstr = e.target?.result as ArrayBuffer;
      this.workbook = XLSX.read(bstr, { type: 'array' });
      this.sheetName = this.workbook.SheetNames[0];
      const worksheet = this.workbook.Sheets[this.sheetName];
      this.data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
    };
    reader.readAsArrayBuffer(file);
  }
  editRow(index: number): void {
    if (index === 0) {
      alert('cannot edit header row');
      return;
    }
    if (index < 0 || index >= this.data.length) return;
    const row = this.data[index];
    const current = row[0] ?? '';
    const updated = prompt('Edit first column value', String(current));
    if (updated === null) return;
    row[0] = updated;
  }
  deleteRow(index: number): void {
    if (!this.data || this.data.length === 0) {
      console.warn('No sheet data loaded');
      return;
    }
    if (index === 0) {
      alert('cannot delete header row');
      return;
    }
    if (index < 0 || index >= this.data.length) {
      console.error('row index out of range', index);
      return;
    }
    this.data.splice(index, 1);
    const updatedWs = XLSX.utils.aoa_to_sheet(this.data);
    const wb = this.workbook ? this.workbook : XLSX.utils.book_new();
    const name =
      this.sheetName ||
      (wb && wb.SheetNames && wb.SheetNames.length
        ? wb.SheetNames[0]
        : 'Sheet1');
    wb.Sheets[name] = updatedWs;
    if (!wb.SheetNames.includes(name)) {
      wb.SheetNames.push(name);
    }
    this.workbook = wb;
    
  }
  downloadFile(filename = 'UpdatedFile.xlsx'): void {
    const ws = XLSX.utils.aoa_to_sheet(this.data);
    const wb = this.workbook ? this.workbook : XLSX.utils.book_new();
    const name = this.sheetName || 'Sheet1';
    wb.Sheets[name] = ws;
    if (!wb.SheetNames.includes(name)) wb.SheetNames.push(name);
    XLSX.writeFile(wb, filename);
  }
}
