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
    void fillsDottedDocumentWithoutBundlingPatientTemplate() throws Exception {
        byte[] template;
        try (XWPFDocument document = new XWPFDocument(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("Họ và tên (In hoa) :....................");
            document.createParagraph().createRun().setText("LÝ DO VÀO VIỆN :....................");
            document.createParagraph().createRun().setText("Chẩn đoán ban đầu :....................");
            document.write(output);
            template = output.toByteArray();
        }
        MockMultipartFile file = new MockMultipartFile("template", "template.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", template);
        try (XWPFDocument original = service.open(file)) {
            byte[] result = service.generate(original, Map.of(
                "ho_ten", "Nguyễn Văn A", "ly_do_vao_vien", "Đau họng", "chan_doan_ban_dau", "Viêm họng"));
            try (XWPFDocument filled = new XWPFDocument(new ByteArrayInputStream(result))) {
                String text = filled.getParagraphs().stream().map(p -> p.getText()).reduce("", (a, b) -> a + b);
                assertTrue(text.contains("Nguyễn Văn A"));
                assertTrue(text.contains("Đau họng"));
                assertTrue(text.contains("Viêm họng"));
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
}
