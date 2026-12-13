package com.example.autofill;

import static org.junit.jupiter.api.Assertions.*;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.Map;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;
import org.springframework.mock.web.MockMultipartFile;

class DocumentServiceTest {
    private final DocumentService service = new DocumentService();

    @Test
    void groupsFieldsByRomanNumberedHeadingsInTemplate() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("I. Hành chính");
            document.createParagraph().createRun().setText("Họ tên: {{ho_ten}}");
            document.createParagraph().createRun().setText("II. Lý do vào viện");
            document.createParagraph().createRun().setText("Lý do: {{ly_do_vao_vien}}");
            assertEquals("I. Hành chính", service.fields(document).get(0).section());
            assertEquals("II. Lý do vào viện", service.fields(document).get(1).section());
        }
    }

    @Test
    void groupsDottedFieldOnSameLineAsRomanHeading() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("I. HÀNH CHÍNH :");
            document.createParagraph().createRun().setText("Tên: ........");
            document.createParagraph().createRun().setText("II. LÝ DO VÀO VIỆN :........");
            var fields = service.fields(document);
            assertEquals("I. HÀNH CHÍNH", fields.get(0).section());
            assertEquals("II. LÝ DO VÀO VIỆN", fields.get(1).section());
            assertEquals("LÝ DO VÀO VIỆN", fields.get(1).label());
        }
    }

    @Test
    void treatsUnnumberedSummaryAsItsOwnSection() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("IV. KHÁM BỆNH:");
            document.createParagraph().createRun().setText("Chẩn đoán: {{chan_doan}}");
            document.createParagraph().createRun().setText("TỔNG KẾT BỆNH ÁN");
            document.createParagraph().createRun().setText("Phương pháp điều trị: {{phuong_phap_dieu_tri}}");
            var fields = service.fields(document);
            assertEquals("IV. KHÁM BỆNH", fields.get(0).section());
            assertEquals("TỔNG KẾT BỆNH ÁN", fields.get(1).section());
        }
    }

    @Test
    void fillsHealthCardCharactersWithoutFormatValidation() throws Exception {
        byte[] template;
        try (XWPFDocument document = new XWPFDocument(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("I. HÀNH CHÍNH :");
            document.createParagraph().createRun().setText("Số thẻ BHYT ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐");
            assertEquals(new DocumentService.Field("so_the_bhyt", "Số thẻ BHYT", "I. HÀNH CHÍNH"),
                service.fields(document).get(0));
            document.write(output);
            template = output.toByteArray();
        }
        try (XWPFDocument document = service.open(template);
             XWPFDocument filled = service.open(service.generate(document, Map.of("so_the_bhyt", "GD4010123456789")))) {
            assertEquals("Số thẻ BHYT G D 4 0 1 0 1 2 3 4 5 6 7 8 9", filled.getParagraphs().get(1).getText());
        }
        try (XWPFDocument document = service.open(template);
             XWPFDocument filled = service.open(service.generate(document, Map.of("so_the_bhyt", "invalid")))) {
            assertTrue(filled.getParagraphs().get(1).getText().contains("i n v a l i d"));
        }
    }

    @Test
    void discoversAndFillsLabelsFromUploadedDottedTemplate() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("Custom visit code: ........");
            assertEquals(new DocumentService.Field("custom_visit_code", "Custom visit code"), service.fields(document).get(0));
            byte[] result = service.generate(document, Map.of("custom_visit_code", "ABC-123"));
            try (XWPFDocument filled = new XWPFDocument(new ByteArrayInputStream(result))) {
                assertEquals("Custom visit code:ABC-123", filled.getParagraphs().get(0).getText());
            }
        }
    }

    @Test
    void fillsDottedDocumentWithoutBundlingPatientTemplate() throws Exception {
        byte[] template;
        try (XWPFDocument document = new XWPFDocument(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("Họ và tên (In hoa) :....................");
            document.createParagraph().createRun().setText("LÝ DO VÀO VIỆN :....................");
            document.createParagraph().createRun().setText("III. BỆNH ÁN - 1. Bệnh sử: ....................");
            document.createParagraph().createRun().setText("Quá trình bệnh lý:....................");
            document.createParagraph().createRun().setText("Chẩn đoán ban đầu :....................");
            document.write(output);
            template = output.toByteArray();
        }
        MockMultipartFile file = new MockMultipartFile("template", "template.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", template);
        try (XWPFDocument original = service.open(file)) {
            byte[] result = service.generate(original, Map.of(
                "ho_ten", "Nguyễn Văn A", "ly_do_vao_vien", "Đau họng", "chan_doan_ban_dau", "Viêm họng",
                "qua_trinh_benh_ly", "Viêm họng", "benh_su", "Viêm họng"));
            try (XWPFDocument filled = new XWPFDocument(new ByteArrayInputStream(result))) {
                String text = filled.getParagraphs().stream().map(p -> p.getText()).reduce("", (a, b) -> a + b);
                assertTrue(text.contains("Nguyễn Văn A"));
                assertTrue(text.contains("Đau họng"));
                assertTrue(text.contains("Viêm họng"));
                assertTrue(text.contains("Bệnh sử:Viêm họng"));
                assertTrue(text.contains("Quá trình bệnh lý:Viêm họng"));
            }
        }
    }

    @Test
    void requiresUploadedTemplate() {
        assertThrows(IllegalArgumentException.class, () -> service.open((org.springframework.web.multipart.MultipartFile) null));
    }

    @Test
    void discoversAndFillsCustomPlaceholders() throws Exception {
        byte[] template;
        try (XWPFDocument document = new XWPFDocument(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("Bệnh nhân: {{ho_ten}}; chẩn đoán: {{chan_doan_ban_dau}}");
            document.write(output);
            template = output.toByteArray();
        }
        MockMultipartFile file = new MockMultipartFile("template", "template.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", template);
        try (XWPFDocument document = service.open(file)) {
            assertEquals(2, service.fields(document).size());
            byte[] result = service.generate(document, Map.of("ho_ten", "Nguyễn Văn A", "chan_doan_ban_dau", "Viêm họng"));
            try (XWPFDocument filled = new XWPFDocument(new ByteArrayInputStream(result))) {
                assertEquals("Bệnh nhân: Nguyễn Văn A; chẩn đoán: Viêm họng", filled.getParagraphs().get(0).getText());
            }
        }
    }

    @Test
    void mapsCompactLabelsInUploadedTemplateToPatientFields() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("Nghềnghiệp:........ Dântộc:........ Ngoạikiều:........");
            document.createParagraph().createRun().setText("Quátrìnhbệnhlý:........");
            var fields = service.fields(document);
            assertEquals(java.util.List.of("nghe_nghiep", "dan_toc", "quoc_tich", "qua_trinh_benh_ly"),
                fields.stream().map(DocumentService.Field::name).toList());
            byte[] result = service.generate(document, Map.of("nghe_nghiep", "Bác sĩ", "dan_toc", "Kinh",
                "quoc_tich", "Việt Nam", "qua_trinh_benh_ly", "Đau họng"));
            try (XWPFDocument filled = service.open(result)) {
                String text = filled.getParagraphs().stream().map(p -> p.getText()).reduce("", String::concat);
                assertTrue(text.contains("Bác sĩ"));
                assertTrue(text.contains("Kinh"));
                assertTrue(text.contains("Việt Nam"));
                assertTrue(text.contains("Đau họng"));
            }
        }
    }

    @Test
    void fillsMixedTokenAndDottedFields() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("Họ tên: {{ho_ten}}");
            document.createParagraph().createRun().setText("Nghềnghiệp:........");
            assertEquals(java.util.List.of("ho_ten", "nghe_nghiep"),
                service.fields(document).stream().map(DocumentService.Field::name).toList());
            byte[] result = service.generate(document, Map.of("ho_ten", "Nguyễn Văn A", "nghe_nghiep", "Bác sĩ"));
            try (XWPFDocument filled = service.open(result)) {
                assertEquals("Họ tên: Nguyễn Văn A", filled.getParagraphs().get(0).getText());
                assertTrue(filled.getParagraphs().get(1).getText().contains("Bác sĩ"));
            }
        }
    }

    @Test
    void discoversAndFillsLabelsWithoutLiteralDots() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("MÃ BN:");
            document.createParagraph().createRun().setText("SỐ HSBA:");
            var person = document.createParagraph();
            person.createRun().setText("Họ và tên (In hoa):");
            person.createRun().addTab();
            person.createRun().setText("2. Sinh ngày:");
            assertEquals(java.util.List.of("ma_benh_nhan", "so_luu_tru", "ho_ten", "ngay_sinh"),
                service.fields(document).stream().map(DocumentService.Field::name).toList());
            byte[] result = service.generate(document, Map.of("ma_benh_nhan", "BN123", "so_luu_tru", "HS456",
                "ho_ten", "Nguyễn Văn A", "ngay_sinh", "01/01/1990"));
            try (XWPFDocument filled = service.open(result)) {
                assertEquals("MÃ BN: BN123", filled.getParagraphs().get(0).getText());
                assertEquals("SỐ HSBA: HS456", filled.getParagraphs().get(1).getText());
                assertTrue(filled.getParagraphs().get(2).getText().contains("Họ và tên (In hoa): Nguyễn Văn A"));
                assertTrue(filled.getParagraphs().get(2).getText().contains("Sinh ngày: 01/01/1990"));
            }
        }
    }

    @Test
    void mapsTabbedAndPunctuationVariationsWithoutFalseHeadings() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("KHOA KHÁM BỆNH");
            document.createParagraph().createRun().setText("Xã, phường........ Huyện (Q, Tx)........");
            var history = document.createParagraph();
            history.createRun().setText("+");
            history.createRun().addTab();
            history.createRun().setText("Bản");
            history.createRun().addTab();
            history.createRun().setText("thân: ........");
            document.createParagraph().createRun().setText("Giám đốc bệnh viện");
            assertEquals(java.util.List.of("xa_phuong", "quan_huyen", "tien_su_ban_than"),
                service.fields(document).stream().map(DocumentService.Field::name).toList());
        }
    }

    @Test
    void doesNotDuplicateValueAfterReplacingNamedPlaceholder() throws Exception {
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("Họ và tên (In hoa): {{ho_ten}}");
            byte[] result = service.generate(document, Map.of("ho_ten", "Nguyễn Văn A"));
            try (XWPFDocument filled = service.open(result)) {
                assertEquals("Họ và tên (In hoa): Nguyễn Văn A", filled.getParagraphs().get(0).getText());
            }
        }
    }

    @Test
    void placesYearInLastFourBirthBoxesAndDerivesAge() throws Exception {
        int year = java.time.Year.now(java.time.ZoneId.of("Asia/Ho_Chi_Minh")).getValue() - 30;
        try (XWPFDocument document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("Tuổi");
            document.createParagraph().createRun().setText("Sinh ngày: ☐ ☐ ☐ ☐ ☐ ☐ ☐ ☐");
            document.createParagraph().createRun().setText("Số thẻ BHYT");
            byte[] result = service.generate(document, Map.of("ngay_sinh", Integer.toString(year), "so_the_bhyt", "ABC-123"));
            try (XWPFDocument filled = service.open(result)) {
                assertEquals("Tuổi 30", filled.getParagraphs().get(0).getText());
                assertTrue(filled.getParagraphs().get(1).getText().contains("☐ ☐ ☐ ☐"));
                assertTrue(filled.getParagraphs().get(1).getText().replace(" ", "").contains(Integer.toString(year)));
                assertEquals("Số thẻ BHYT ABC-123", filled.getParagraphs().get(2).getText());
            }
        }
    }
}
