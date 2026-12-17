import { CommonModule } from '@angular/common';
import { HttpClient, HttpErrorResponse } from '@angular/common/http';
import { Component, OnInit, computed, signal } from '@angular/core';
import { FormsModule } from '@angular/forms';
import { firstValueFrom } from 'rxjs';

interface Field { name: string; label: string; section: string; }
interface SourceColumn extends Field { mappedNames: string[]; }
interface StoredDocument { id: number; fileName: string; version: number; createdAt: string; kind?: string; }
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
  readonly fixedValues: Readonly<Record<string, string>> = {
    ly_do_vao_vien: 'Tái khám',
    qua_trinh_benh_ly: 'Tái khám',
    kham_toan_than: 'Bệnh tỉnh, da niêm hồng.',
    kham_cac_bo_phan: 'Tim đều, phổi ran thô, bụng mềm'
  };
  readonly documents = signal<StoredDocument[]>([]);
  readonly documentId = signal<number | undefined>(undefined);
  readonly medicalDocumentId = signal<number | undefined>(undefined);
  readonly treatmentDocumentId = signal<number | undefined>(undefined);
  readonly medicalDocuments = computed(() => this.documents().filter(item => item.kind !== 'treatment'));
  readonly treatmentDocuments = computed(() => this.documents().filter(item => item.kind === 'treatment'));
  private medicalDetail?: DocumentDetail;
  private treatmentDetail?: DocumentDetail;

  private useDocument(detail: DocumentDetail, treatment: boolean): void {
    if (treatment) {
      this.treatmentDocumentId.set(detail.id);
      this.treatmentDetail = detail;
    } else {
      this.medicalDocumentId.set(detail.id);
      this.medicalDetail = detail;
    }
    const fields = new Map<string, Field>();
    for (const item of [this.medicalDetail, this.treatmentDetail])
      for (const field of item?.fields ?? []) fields.set(field.name, field);
    this.detail.set({...detail, fields: [...fields.values()], fieldCount: fields.size});
    this.documentId.set(detail.id);
    this.selectPatient();
  }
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

  private trimmedValues(values: Patient): Patient {
    return Object.fromEntries(Object.entries(values).map(([name, value]) => [name, value.trim()]));
  }

  ngOnInit(): void { void this.loadDocuments(); }

  async loadDocuments(): Promise<void> {
    this.busy.set(true);
    this.loadingMessage.set('Đang tải danh sách mẫu Word...');
    try {
      this.documents.set(await firstValueFrom(this.http.get<StoredDocument[]>('/api/documents')));
      const medical = this.medicalDocuments()[0];
      if (medical) await this.loadDocument(medical.id);
      const treatment = this.treatmentDocuments().find(item => item.fileName === 'Mẫu tờ điều trị.docx' && item.version === 1)
        ?? this.treatmentDocuments()[0];
      if (treatment) await this.loadDocument(treatment.id, true);
      else await this.chooseTreatmentTemplate();
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async onTemplate(event: Event, treatment = false): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    input.value = '';
    this.busy.set(true);
    this.loadingMessage.set('Đang lưu mẫu Word...');
    this.status.set('Đang lưu mẫu Word và tạo phiên bản...');
    try {
      const form = new FormData(); form.append('template', file);
      form.append('kind', treatment ? 'treatment' : 'medical');
      const detail = await firstValueFrom(this.http.post<DocumentDetail>('/api/documents', form));      this.useDocument(detail, treatment);
      this.documents.set(await firstValueFrom(this.http.get<StoredDocument[]>('/api/documents')));
      this.status.set(`Đã lưu ${detail.fileName}, phiên bản ${detail.version} với ${detail.fieldCount} trường.`);
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async chooseTreatmentTemplate(): Promise<void> {
    this.busy.set(true);
    this.loadingMessage.set('Đang mở mẫu điều trị...');
    try {
      const detail = await firstValueFrom(this.http.post<DocumentDetail>('/api/documents/treatment', {}));
      this.useDocument(detail, true);
      this.documents.set(await firstValueFrom(this.http.get<StoredDocument[]>('/api/documents')));
      this.status.set('Đã chọn mẫu điều trị trống, đã bỏ dữ liệu cũ và nền vàng.');
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async loadDocument(id: number, treatment = false): Promise<void> {
    this.busy.set(true);
    this.loadingMessage.set('Đang mở mẫu Word...');
    try {
      this.useDocument(await firstValueFrom(this.http.get<DocumentDetail>(`/api/documents/${id}`)), treatment);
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
      const result = await firstValueFrom(this.http.post<{rows: Patient[]; columns: SourceColumn[]}>('/api/patients', form));      this.rows.set(result.rows.map(row => this.trimmedValues(row)));
      this.sourceColumns.set(result.columns);
      this.selected.set(0);
      this.patientPage.set(0);
      this.selectPatient();
      this.status.set(`Đã đọc ${this.rows().length} bệnh nhân. Kiểm tra các giá trị trước khi tải Word.`);
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  selectPatient(): void {    this.userFields.set(new Set());
    if (!Number.isInteger(this.selected()) || this.selected() < 0 || this.selected() >= this.rows().length) this.selected.set(0);
    const page = Math.floor(this.selected() / this.patientPageSize);
    if (page !== this.patientPage()) {
      this.patientPage.set(page);
    }
    const row = this.rows()[this.selected()] ?? {};
    const values = Object.fromEntries((this.detail()?.fields ?? []).map(field =>
      [field.name, this.fixedValues[field.name] ?? (row[field.name] || (field.name === 'quoc_tich' ? 'Việt Nam' : ''))]));
    if (values['ho_ten']) values['ho_ten'] = values['ho_ten'].toLocaleUpperCase('vi-VN');
    const age = this.ageFromBirth(values['ngay_sinh']);
    if (age && this.detail()?.fields.some(field => field.name === 'tuoi')) values['tuoi'] = age;
    this.values.set(values);
  }

  updateValue(name: string, value: string): void {    if (name === 'ho_ten') value = value.toLocaleUpperCase('vi-VN');
    if (this.fixedValues[name] !== undefined) return;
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
    if (this.fixedValues[field.name] !== undefined) return 'Mặc định';
    if (this.userFields().has(field.name)) return 'Từ người dùng';
    const source = this.sourceValue(field).trim();
    const current = (this.values()[field.name] ?? '').trim();
    if (!current) return source ? 'Đã xóa' : 'Thiếu dữ liệu';
    if (field.name === 'quoc_tich' && !source && current === 'Việt Nam') return 'Mặc định';
    return current === source ? 'Từ danh sách' : 'Tự động';
  }

  trackField(_index: number, field: Field): string { return field.name; }

  async download(treatment = false): Promise<void> {
    if (!treatment && !this.medicalDocumentId()) { this.status.set('Chọn hoặc tải mẫu bệnh án trước.'); return; }
    this.busy.set(true);
    this.loadingMessage.set('Đang tạo file Word...');
    this.status.set('Đang tạo file Word...');
    try {
      const form = new FormData();
      form.append('documentId', String(this.medicalDocumentId()));
      if (this.treatmentDocumentId()) form.append('treatmentDocumentId', String(this.treatmentDocumentId()));
      form.append('values', JSON.stringify(this.trimmedValues({...this.rows()[this.selected()], ...this.values()})));
      const response = await firstValueFrom(this.http.post(treatment ? '/api/generate/treatment' : '/api/generate', form, {responseType: 'blob'}));
      if (!response.size) throw new Error('File Word trả về rỗng.');
      const signature = new Uint8Array(await response.slice(0, 2).arrayBuffer());
      if (signature[0] !== 0x50 || signature[1] !== 0x4b)
        throw new Error('Máy chủ không trả về file .docx hợp lệ.');
      const url = URL.createObjectURL(response);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${treatment ? 'To_dieu_tri' : 'Benh_an'}_${(this.values()['ho_ten'] || 'benh_nhan').replace(/[^\p{L}\p{N}_-]+/gu, '_')}.docx`;
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      setTimeout(() => { link.remove(); URL.revokeObjectURL(url); }, 60000);
      this.status.set('Đã tạo file. Hãy mở Word để kiểm tra trước khi sử dụng.');
    } catch (error) { await this.showError(error); }
    finally { this.busy.set(false); }
  }

  async downloadZip(): Promise<void> {
    if (!this.medicalDocumentId() || !this.rows().length) return;
    this.busy.set(true);
    this.loadingMessage.set('Đang tạo ZIP cho cả danh sách...');
    this.status.set('Đang tạo file ZIP cho toàn bộ danh sách...');
    try {
      const form = new FormData();
      form.append('documentId', String(this.medicalDocumentId()));
      if (this.treatmentDocumentId()) form.append('treatmentDocumentId', String(this.treatmentDocumentId()));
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
      this.status.set(`Đã tạo ZIP gồm ${this.rows().length * 2} file Word: mỗi bệnh nhân có bệnh án và tờ điều trị.`);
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
