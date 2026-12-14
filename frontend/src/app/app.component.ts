import { CommonModule } from '@angular/common';
import { HttpClient, HttpErrorResponse } from '@angular/common/http';
import { Component, ElementRef, OnDestroy, OnInit, ViewChild, computed, signal } from '@angular/core';
import { FormsModule } from '@angular/forms';
import { firstValueFrom } from 'rxjs';
import { renderAsync } from 'docx-preview';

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
export class AppComponent implements OnInit, OnDestroy {
  @ViewChild('previewDialog', {static: true}) previewDialog!: ElementRef<HTMLDialogElement>;
  @ViewChild('testButton', {static: true}) testButton!: ElementRef<HTMLButtonElement>;
  @ViewChild('previewFrame', {static: true}) previewFrame!: ElementRef<HTMLIFrameElement>;
  readonly previewRendering = signal(false);
  readonly previewError = signal('');
  readonly previewName = signal('');
  private previewBlob?: Blob;
  private previewSnapshot = '';
  private readonly recentPreviews = new Map<string, {docx: Blob; name: string; created: number}>();
  readonly documents = signal<StoredDocument[]>([]);
  readonly documentId = signal<number | undefined>(undefined);
  readonly detail = signal<DocumentDetail | undefined>(undefined);
  readonly rows = signal<Patient[]>([]);
  readonly sourceColumns = signal<SourceColumn[]>([]);
  readonly values = signal<Patient>({});
  readonly userFields = signal<ReadonlySet<string>>(new Set());
  readonly selected = signal(0);
  readonly patientPageSize = 100;
  readonly patientPage = signal(0);
  readonly visiblePatients = computed(() => {
    const start = this.patientPage() * this.patientPageSize;
    return this.rows().slice(start, start + this.patientPageSize).map((row, offset) => ({row, index: start + offset}));
  });
  readonly patientPageCount = computed(() => Math.ceil(this.rows().length / this.patientPageSize));
  readonly fieldSections = computed(() => {
    const groups = new Map<string, Field[]>();
    for (const field of this.detail()?.fields ?? []) {
      const title = field.section || 'Các trường khác';
      if (!groups.has(title)) groups.set(title, []);
      groups.get(title)!.push(field);
    }
    return [...groups].map(([title, fields]) => ({title, fields}));
  });
  readonly fieldLabels = computed(() => new Map((this.detail()?.fields ?? []).map(field => [field.name, field.label])));
  readonly counts = computed(() => {
    let filled = 0, matched = 0, edited = 0;
    for (const field of this.detail()?.fields ?? []) {
      if (this.values()[field.name]?.trim()) filled++;
      const status = this.fieldStatus(field);
      if (status === 'Từ danh sách') matched++;
      if (status === 'Từ người dùng') edited++;
    }
    return {filled, matched, edited};
  });
  readonly status = signal('');
  readonly busy = signal(false);
  readonly loadingMessage = signal('');

  constructor(private http: HttpClient) {}

  ngOnDestroy(): void { this.clearPreview(); this.recentPreviews.clear(); }

  closePreview(): void {
    this.previewDialog.nativeElement.close();
    this.testButton.nativeElement.focus();
  }

  private clearPreview(): void {
    if (this.previewDialog?.nativeElement.open) this.previewDialog.nativeElement.close();
    this.previewFrame?.nativeElement.contentDocument?.body?.replaceChildren();
    this.previewBlob = undefined;
    this.previewSnapshot = '';
  }

  private trimmedValues(values: Patient): Patient {
    return Object.fromEntries(Object.entries(values).map(([name, value]) => [name, value.trim()]));
  }

  private snapshot(): string { return JSON.stringify([this.documentId(), this.trimmedValues(this.values())]); }

  async testDocument(): Promise<void> {
    if (!this.documentId() || this.busy()) return;
    const snapshot = this.snapshot();
    if (snapshot === this.previewSnapshot && this.previewBlob) {
      this.previewDialog.nativeElement.showModal();
      return;
    }
    this.clearPreview();
    const now = Date.now();
    for (const [key, value] of this.recentPreviews) {
      if (now - value.created >= 5 * 60_000) this.recentPreviews.delete(key);
    }
    this.busy.set(true);
    this.previewError.set('');
    this.previewRendering.set(true);
    this.loadingMessage.set('Đang tạo bản kiểm thử...');
    try {
      this.previewName.set(this.values()['ho_ten'] || 'Bệnh án');
      this.previewDialog.nativeElement.showModal();
      const cached = this.recentPreviews.get(snapshot);
      let docx: Blob;
      if (cached) {
        this.recentPreviews.delete(snapshot);
        this.recentPreviews.set(snapshot, cached);
        docx = cached.docx;
      } else {
        const form = new FormData();
        form.append('documentId', String(this.documentId()));
        form.append('values', JSON.stringify(this.trimmedValues(this.values())));
        docx = await firstValueFrom(this.http.post('/api/generate', form, {responseType: 'blob'}));
        const signature = new Uint8Array(await docx.slice(0, 2).arrayBuffer());
        if (signature[0] !== 0x50 || signature[1] !== 0x4b) throw new Error('File DOCX không hợp lệ.');
      }
      if (snapshot !== this.snapshot() || !this.previewDialog.nativeElement.open) return;
      const name = this.values()['ho_ten'] || 'Bệnh án';
      await this.openPreview(snapshot, docx, name);
      this.recentPreviews.set(snapshot, {docx, name, created: Date.now()});
      while (this.recentPreviews.size > 3 || [...this.recentPreviews.values()].reduce((sum, item) => sum + item.docx.size, 0) > 8 * 1024 * 1024)
        this.recentPreviews.delete(this.recentPreviews.keys().next().value!);
      this.status.set('Đã mở bản kiểm thử DOCX.');
    } catch (error) {
      await this.showError(error);
      this.previewError.set(this.status());
    } finally { this.previewRendering.set(false); this.busy.set(false); }
  }

  private async openPreview(snapshot: string, docx: Blob, name: string): Promise<void> {
    this.previewName.set(name);
    this.previewRendering.set(true);
    const iframe = this.previewFrame.nativeElement;
    if (!iframe.contentDocument?.body) {
      await new Promise<void>((resolve, reject) => {
        const timer = setTimeout(() => { iframe.removeEventListener('load', loaded); reject(new Error('Khung xem chưa sẵn sàng. Vui lòng thử lại.')); }, 10000);
        const loaded = () => { clearTimeout(timer); resolve(); };
        iframe.addEventListener('load', loaded, {once: true});
        if (iframe.contentDocument?.body) { iframe.removeEventListener('load', loaded); loaded(); }
      });
    }
    const frame = iframe.contentDocument;
    if (!frame) throw new Error('Không mở được khung xem DOCX.');
    frame.body.replaceChildren();
    frame.head.replaceChildren();
    const style = frame.createElement('style');
    style.textContent = 'body{margin:0;background:#e5e7eb} .docx-wrapper{padding:16px!important}';
    frame.head.appendChild(style);
    const content = frame.createElement('div');
    frame.body.appendChild(content);
    await renderAsync(await docx.arrayBuffer(), content, frame.head, {
      useBase64URL: true, ignoreLastRenderedPageBreak: true, ignoreHeight: true,
      experimental: true, renderAltChunks: false,
    });
    for (const link of Array.from(frame.querySelectorAll('a'))) {
      link.setAttribute('target', '_blank');
      link.setAttribute('rel', 'noopener noreferrer');
    }
    this.previewBlob = docx;
    this.previewSnapshot = snapshot;
    this.previewRendering.set(false);
  }

  ngOnInit(): void { void this.loadDocuments(); }

  async loadDocuments(): Promise<void> {
    this.busy.set(true);
    this.loadingMessage.set('Đang tải danh sách mẫu Word...');
    try {
      this.documents.set(await firstValueFrom(this.http.get<StoredDocument[]>('/api/documents')));
      if (!this.documentId() && this.documents().length) await this.loadDocument(this.documents()[0].id);
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async onTemplate(event: Event): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    input.value = '';
    this.busy.set(true);
    this.loadingMessage.set('Đang lưu mẫu Word...');
    this.status.set('Đang lưu mẫu Word và tạo phiên bản...');
    try {
      const form = new FormData(); form.append('template', file);
      const detail = await firstValueFrom(this.http.post<DocumentDetail>('/api/documents', form));
      this.recentPreviews.clear();
      this.detail.set(detail);
      this.documentId.set(detail.id);
      this.selectPatient();
      this.documents.set(await firstValueFrom(this.http.get<StoredDocument[]>('/api/documents')));
      this.status.set(`Đã lưu ${detail.fileName}, phiên bản ${detail.version} với ${detail.fieldCount} trường.`);
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async loadDocument(id: number): Promise<void> {
    this.busy.set(true);
    this.loadingMessage.set('Đang mở mẫu Word...');
    try {
      this.detail.set(await firstValueFrom(this.http.get<DocumentDetail>(`/api/documents/${id}`)));
      this.documentId.set(id);
      this.selectPatient();
      this.status.set(`Đang dùng ${this.detail()!.fileName}, phiên bản ${this.detail()!.version}.`);
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async onPatients(event: Event): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    input.value = '';
    this.busy.set(true);
    this.loadingMessage.set('Đang đọc danh sách bệnh nhân...');
    try {
      const form = new FormData(); form.append('file', file);
      const result = await firstValueFrom(this.http.post<{rows: Patient[]; columns: SourceColumn[]}>('/api/patients', form));
      this.recentPreviews.clear();
      this.rows.set(result.rows.map(row => this.trimmedValues(row)));
      this.sourceColumns.set(result.columns);
      this.selected.set(0);
      this.patientPage.set(0);
      this.selectPatient();
      this.status.set(`Đã đọc ${this.rows().length} bệnh nhân. Kiểm tra các giá trị trước khi tải Word.`);
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  selectPatient(): void {
    this.clearPreview();
    this.userFields.set(new Set());
    if (!Number.isInteger(this.selected()) || this.selected() < 0 || this.selected() >= this.rows().length) this.selected.set(0);
    const page = Math.floor(this.selected() / this.patientPageSize);
    if (page !== this.patientPage()) {
      this.patientPage.set(page);
    }
    const row = this.rows()[this.selected()] ?? {};
    const values = Object.fromEntries((this.detail()?.fields ?? []).map(field =>
      [field.name, row[field.name] || (field.name === 'quoc_tich' ? 'Việt Nam' : '')]));
    const age = this.ageFromBirth(values['ngay_sinh']);
    if (age && this.detail()?.fields.some(field => field.name === 'tuoi')) values['tuoi'] = age;
    this.values.set(values);
  }

  updateValue(name: string, value: string): void {
    this.clearPreview();
    this.userFields.update(fields => new Set([...fields, name]));
    this.values.update(current => {
      const updated = {...current, [name]: value};
      if (name === 'ngay_sinh' && this.detail()?.fields.some(field => field.name === 'tuoi'))
        updated['tuoi'] = this.ageFromBirth(value);
      return updated;
    });
  }

  private ageFromBirth(value: string | undefined): string {
    const years = value?.match(/\b(?:19|20)\d{2}\b/g);
    if (!years?.length) return '';
    const age = new Date().getFullYear() - Number(years[years.length - 1]);
    return age >= 0 && age <= 125 ? String(age) : '';
  }

  changePatientPage(page: number): void {
    this.patientPage.set(Math.max(0, Math.min(this.patientPageCount() - 1, page)));
    this.selected.set(this.patientPage() * this.patientPageSize);
    this.selectPatient();
  }

  trackPatient(_index: number, item: {index: number}): number { return item.index; }

  sourceValue(field: Field): string { return this.rows()[this.selected()]?.[field.name] ?? ''; }

  mappedFields(column: SourceColumn): string {
    const labels = column.mappedNames.map(name => this.fieldLabels().get(name)).filter((label): label is string => !!label);
    return labels.length ? labels.join(', ') : 'Chưa có trong mẫu Word';
  }

  fieldStatus(field: Field): string {
    if (this.userFields().has(field.name)) return 'Từ người dùng';
    const source = this.sourceValue(field).trim();
    const current = (this.values()[field.name] ?? '').trim();
    if (!current) return source ? 'Đã xóa' : 'Thiếu dữ liệu';
    if (field.name === 'quoc_tich' && !source && current === 'Việt Nam') return 'Mặc định';
    return current === source ? 'Từ danh sách' : 'Tự động';
  }

  trackField(_index: number, field: Field): string { return field.name; }

  async download(): Promise<void> {
    if (!this.documentId()) { this.status.set('Chọn hoặc tải mẫu Word trước khi tạo bệnh án.'); return; }
    this.busy.set(true);
    this.loadingMessage.set('Đang tạo file Word...');
    this.status.set('Đang tạo file Word...');
    try {
      const form = new FormData();
      form.append('documentId', String(this.documentId()));
      form.append('values', JSON.stringify(this.trimmedValues(this.values())));
      const response = this.previewSnapshot === this.snapshot() && this.previewBlob
        ? this.previewBlob : await firstValueFrom(this.http.post('/api/generate', form, {responseType: 'blob'}));
      if (!response.size) throw new Error('File Word trả về rỗng.');
      const signature = new Uint8Array(await response.slice(0, 2).arrayBuffer());
      if (signature[0] !== 0x50 || signature[1] !== 0x4b)
        throw new Error('Máy chủ không trả về file .docx hợp lệ.');
      const url = URL.createObjectURL(response);
      const link = document.createElement('a');
      link.href = url;
      link.download = `Benh_an_${(this.values()['ho_ten'] || 'benh_nhan').replace(/[^\p{L}\p{N}_-]+/gu, '_')}.docx`;
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      setTimeout(() => { link.remove(); URL.revokeObjectURL(url); }, 60000);
      this.status.set('Đã tạo file. Hãy mở Word để kiểm tra trước khi sử dụng.');
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async downloadZip(): Promise<void> {
    if (!this.documentId() || !this.rows().length) return;
    this.busy.set(true);
    this.loadingMessage.set('Đang tạo ZIP cho cả danh sách...');
    this.status.set('Đang tạo file ZIP cho toàn bộ danh sách...');
    try {
      const form = new FormData();
      form.append('documentId', String(this.documentId()));
      form.append('rows', JSON.stringify(this.rows().map((row, index) => this.trimmedValues(index === this.selected()
        ? {...row, ...this.values()} : row))));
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
      this.status.set(`Đã tạo ZIP gồm ${this.rows().length} file Word.`);
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  private async showError(error: unknown): Promise<void> {
    if (error instanceof HttpErrorResponse && error.error instanceof Blob) {
      try {
        const detail = JSON.parse(await error.error.text()) as {error?: string};
        this.status.set(detail.error || error.message);
        return;
      } catch { /* Use the HTTP error below. */ }
    }
    this.status.set(error instanceof HttpErrorResponse ? (error.error?.error || error.message) : String(error));
  }
}
