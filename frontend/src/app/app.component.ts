import { CommonModule } from '@angular/common';
import { HttpClient, HttpErrorResponse } from '@angular/common/http';
import { Component, OnInit } from '@angular/core';
import { FormsModule } from '@angular/forms';
import { firstValueFrom } from 'rxjs';

interface Field { name: string; label: string; section: string; }
interface SourceColumn extends Field { mappedNames: string[]; }
interface StoredDocument { id: number; fileName: string; version: number; createdAt: string; }
interface DocumentDetail extends StoredDocument { fields: Field[]; fieldCount: number; mode: string; }
type Patient = Record<string, string>;

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './app.component.html',
  styleUrl: './app.component.css'
})
export class AppComponent implements OnInit {
  documents: StoredDocument[] = [];
  documentId?: number;
  detail?: DocumentDetail;
  fieldSections: {title: string; fields: Field[]}[] = [];
  rows: Patient[] = [];
  sourceColumns: SourceColumn[] = [];
  values: Patient = {};
  selected = 0;
  status = '';
  busy = false;
  loadingMessage = '';

  constructor(private http: HttpClient) {}

  ngOnInit(): void { void this.loadDocuments(); }

  async loadDocuments(): Promise<void> {
    this.busy = true;
    this.loadingMessage = 'Đang tải danh sách mẫu Word...';
    try {
      this.documents = await firstValueFrom(this.http.get<StoredDocument[]>('/api/documents'));
      if (!this.documentId && this.documents.length) await this.loadDocument(this.documents[0].id);
    } catch (error) { await this.showError(error); }
    finally { this.busy = false; }
  }

  async onTemplate(event: Event): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    input.value = '';
    this.busy = true;
    this.loadingMessage = 'Đang lưu mẫu Word...';
    this.status = 'Đang lưu mẫu Word và tạo phiên bản...';
    try {
      const form = new FormData(); form.append('template', file);
      const detail = await firstValueFrom(this.http.post<DocumentDetail>('/api/documents', form));
      this.detail = detail;
      this.updateFieldSections();
      this.documentId = detail.id;
      this.selectPatient();
      this.documents = await firstValueFrom(this.http.get<StoredDocument[]>('/api/documents'));
      this.status = `Đã lưu ${detail.fileName}, phiên bản ${detail.version} với ${detail.fieldCount} trường.`;
    } catch (error) { await this.showError(error); }
    finally { this.busy = false; }
  }

  async loadDocument(id: number): Promise<void> {
    this.busy = true;
    this.loadingMessage = 'Đang mở mẫu Word...';
    try {
      this.detail = await firstValueFrom(this.http.get<DocumentDetail>(`/api/documents/${id}`));
      this.updateFieldSections();
      this.documentId = id;
      this.selectPatient();
      this.status = `Đang dùng ${this.detail.fileName}, phiên bản ${this.detail.version}.`;
    } catch (error) { await this.showError(error); }
    finally { this.busy = false; }
  }

  async onPatients(event: Event): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    input.value = '';
    this.busy = true;
    this.loadingMessage = 'Đang đọc danh sách bệnh nhân...';
    try {
      const form = new FormData(); form.append('file', file);
      const result = await firstValueFrom(this.http.post<{rows: Patient[]; columns: SourceColumn[]}>('/api/patients', form));
      this.rows = result.rows;
      this.sourceColumns = result.columns;
      this.selected = 0;
      this.selectPatient();
      this.status = `Đã đọc ${this.rows.length} bệnh nhân. Kiểm tra các giá trị trước khi tải Word.`;
    } catch (error) { await this.showError(error); }
    finally { this.busy = false; }
  }

  selectPatient(): void {
    const row = this.rows[this.selected] ?? {};
    this.values = Object.fromEntries((this.detail?.fields ?? []).map(field =>
      [field.name, row[field.name] || (field.name === 'quoc_tich' ? 'Việt Nam' : '')]));
  }

  sourceValue(field: Field): string { return this.rows[this.selected]?.[field.name] ?? ''; }

  mappedFields(column: SourceColumn): string {
    const matches = this.detail?.fields.filter(field => column.mappedNames.includes(field.name)) ?? [];
    return matches.length ? matches.map(field => field.label).join(', ') : 'Chưa có trong mẫu Word';
  }

  fieldStatus(field: Field): string {
    const source = this.sourceValue(field).trim();
    const current = (this.values[field.name] ?? '').trim();
    if (!current) return source ? 'Đã xóa' : 'Thiếu dữ liệu';
    if (field.name === 'quoc_tich' && !source && current === 'Việt Nam') return 'Mặc định';
    return current === source ? 'Từ danh sách' : 'Đã chỉnh sửa';
  }

  invalidBhyt(value: string | undefined): boolean {
    if (!value?.trim()) return false;
    return !/^[A-Z]{2}[0-9]{13}$/.test(value.replace(/[\s-]+/g, '').toUpperCase());
  }

  get filledCount(): number {
    return (this.detail?.fields ?? []).filter(field => !!this.values[field.name]?.trim()).length;
  }

  get matchedCount(): number {
    return (this.detail?.fields ?? []).filter(field => this.fieldStatus(field) === 'Từ danh sách').length;
  }

  get editedCount(): number {
    return (this.detail?.fields ?? []).filter(field => this.fieldStatus(field) === 'Đã chỉnh sửa').length;
  }

  get sortedFields(): Field[] {
    return [...(this.detail?.fields ?? [])].sort((left, right) => {
      const rank = (field: Field): number => field.name === 'ho_ten' ? 0 : this.values[field.name]?.trim() ? 1 : 2;
      return rank(left) - rank(right);
    });
  }

  private updateFieldSections(): void {
    const groups = new Map<string, Field[]>();
    for (const field of this.detail?.fields ?? []) {
      const title = field.section || 'Các trường khác';
      if (!groups.has(title)) groups.set(title, []);
      groups.get(title)!.push(field);
    }
    this.fieldSections = [...groups].map(([title, fields]) => ({title, fields}));
  }

  trackField(_index: number, field: Field): string { return field.name; }

  async download(): Promise<void> {
    if (!this.documentId) { this.status = 'Chọn hoặc tải mẫu Word trước khi tạo bệnh án.'; return; }
    this.busy = true;
    this.loadingMessage = 'Đang tạo file Word...';
    this.status = 'Đang tạo file Word...';
    try {
      const form = new FormData();
      form.append('documentId', String(this.documentId));
      form.append('values', JSON.stringify(this.values));
      const response = await firstValueFrom(this.http.post('/api/generate', form, {responseType: 'blob'}));
      if (!response.size) throw new Error('File Word trả về rỗng.');
      const signature = new Uint8Array(await response.slice(0, 2).arrayBuffer());
      if (signature[0] !== 0x50 || signature[1] !== 0x4b)
        throw new Error('Máy chủ không trả về file .docx hợp lệ.');
      const url = URL.createObjectURL(response);
      const link = document.createElement('a');
      link.href = url;
      link.download = `Benh_an_${(this.values['ho_ten'] || 'benh_nhan').replace(/[^\p{L}\p{N}_-]+/gu, '_')}.docx`;
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      setTimeout(() => { link.remove(); URL.revokeObjectURL(url); }, 60000);
      this.status = 'Đã tạo file. Hãy mở Word để kiểm tra trước khi sử dụng.';
    } catch (error) { await this.showError(error); }
    finally { this.busy = false; }
  }

  async downloadZip(): Promise<void> {
    if (!this.documentId || !this.rows.length) return;
    this.busy = true;
    this.loadingMessage = 'Đang tạo ZIP cho cả danh sách...';
    this.status = 'Đang tạo file ZIP cho toàn bộ danh sách...';
    try {
      const form = new FormData();
      form.append('documentId', String(this.documentId));
      form.append('rows', JSON.stringify(this.rows.map((row, index) => index === this.selected
        ? {...row, ...this.values} : row)));
      const response = await firstValueFrom(this.http.post('/api/generate/zip', form, {responseType: 'blob'}));
      if (!response.size) throw new Error('File ZIP trả về rỗng.');
      const url = URL.createObjectURL(response);
      const link = document.createElement('a');
      link.href = url;
      link.download = 'Benh_an_danh_sach.zip';
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      setTimeout(() => { link.remove(); URL.revokeObjectURL(url); }, 60000);
      this.status = `Đã tạo ZIP gồm ${this.rows.length} file Word.`;
    } catch (error) { await this.showError(error); }
    finally { this.busy = false; }
  }

  private async showError(error: unknown): Promise<void> {
    if (error instanceof HttpErrorResponse && error.error instanceof Blob) {
      try {
        const detail = JSON.parse(await error.error.text()) as {error?: string};
        this.status = detail.error || error.message;
        return;
      } catch { /* Use the HTTP error below. */ }
    }
    this.status = error instanceof HttpErrorResponse ? (error.error?.error || error.message) : String(error);
  }
}
