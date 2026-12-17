package com.example.autofill;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.when;

import com.fasterxml.jackson.databind.ObjectMapper;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.time.Instant;
import java.util.ArrayList;
import java.util.List;
import java.util.zip.ZipInputStream;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;
import org.springframework.http.MediaType;
import org.springframework.test.web.servlet.setup.MockMvcBuilders;

class AutoFillControllerTest {
    @Test
    void downloadsZipWithMedicalAndTreatmentDocumentsPerRow() throws Exception {
        byte[] template;
        try (XWPFDocument document = new XWPFDocument(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("Name: {{ho_ten}}");
            document.write(output);
            template = output.toByteArray();
        }
        DocumentRepository repository = mock(DocumentRepository.class);
        when(repository.find(7)).thenReturn(new DocumentRepository.StoredDocument(
            7, "template.docx", 1, Instant.now(), template));
        when(repository.find(8)).thenReturn(new DocumentRepository.StoredDocument(
            8, "custom-treatment.docx", 1, Instant.now(), template));
        ObjectMapper mapper = new ObjectMapper();
        var mvc = MockMvcBuilders.standaloneSetup(
            new AutoFillController(new PatientParser(mapper), new DocumentService(), repository, mapper)).build();
        var response = mvc.perform(org.springframework.test.web.servlet.request.MockMvcRequestBuilders
            .multipart("/api/generate/zip").param("documentId", "7")
            .param("treatmentDocumentId", "8")
            .param("rows", "[{\"ho_ten\":\"Alice\"},{\"ho_ten\":\"Bob\"}]"))
            .andReturn().getResponse();
        assertEquals(200, response.getStatus());
        assertEquals("application/zip", response.getContentType());
        List<String> names = new ArrayList<>();
        List<String> contents = new ArrayList<>();
        try (ZipInputStream zip = new ZipInputStream(new ByteArrayInputStream(response.getContentAsByteArray()))) {
            java.util.zip.ZipEntry entry;
            while ((entry = zip.getNextEntry()) != null) {
                names.add(entry.getName());
                try (XWPFDocument document = new XWPFDocument(new ByteArrayInputStream(zip.readAllBytes()))) {
                    assertEquals(3, document.getParagraphs().size());
                    assertEquals(document.getParagraphs().get(0).getText(), document.getParagraphs().get(2).getText());
                    assertEquals("nextPage", document.getParagraphs().get(1).getCTP().getPPr().getSectPr().getType().getVal().toString());
                    if (entry.getName().startsWith("Benh_an_")) contents.add(document.getParagraphs().get(0).getText());
                    else assertEquals(entry.getName().contains("Alice") ? "Name: ALICE" : "Name: BOB",
                        document.getParagraphs().get(0).getText());
                }
            }
        }
        assertEquals(List.of("Benh_an_1_Alice.docx", "Benh_an_2_Bob.docx"), names);
        assertEquals(List.of("Name: ALICE", "Name: BOB"), contents);
    }

    @Test
    void downloadsTreatmentWithoutMedicalTemplate() throws Exception {
        ObjectMapper mapper = new ObjectMapper();
        var repository = mock(DocumentRepository.class);
        byte[] template;
        try (var document = new XWPFDocument(); var output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("{{ho_ten}} {{ma_benh_nhan}}");
            document.write(output);
            template = output.toByteArray();
        }
        when(repository.find(8)).thenReturn(new DocumentRepository.StoredDocument(
            8, "treatment.docx", 1, Instant.now(), template));
        var mvc = MockMvcBuilders.standaloneSetup(new AutoFillController(
            new PatientParser(mapper), new DocumentService(), repository, mapper)).build();
        var response = mvc.perform(org.springframework.test.web.servlet.request.MockMvcRequestBuilders
            .multipart("/api/generate").param("documentId", "8")
            .param("treatmentDocumentId", "8")
            .param("values", "{\"ho_ten\":\"Nguyễn Văn A\",\"ma_benh_nhan\":\"BN123\"}"))
            .andReturn().getResponse();
        assertEquals(200, response.getStatus());
        try (var document = new XWPFDocument(new ByteArrayInputStream(response.getContentAsByteArray()))) {
            assertTrue(document.getDocument().xmlText().contains("NGUYỄN VĂN A"));
            assertTrue(document.getDocument().xmlText().contains("BN123"));
        }
    }

    @Test
    void downloadsFilledDocxFromSavedVersion() throws Exception {
        byte[] template;
        try (XWPFDocument document = new XWPFDocument(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("Họ và tên: {{ho_ten}}");
            document.write(output);
            template = output.toByteArray();
        }
        DocumentRepository repository = mock(DocumentRepository.class);
        when(repository.find(7)).thenReturn(new DocumentRepository.StoredDocument(
            7, "template.docx", 2, Instant.now(), template));
        when(repository.find(8)).thenReturn(new DocumentRepository.StoredDocument(8, "treatment.docx", 1, Instant.now(), template));
        ObjectMapper mapper = new ObjectMapper();
        var controller = new AutoFillController(new PatientParser(mapper), new DocumentService(), repository, mapper);
        var mvc = MockMvcBuilders.standaloneSetup(controller).build();
        var response = mvc.perform(org.springframework.test.web.servlet.request.MockMvcRequestBuilders
            .multipart("/api/generate")
            .param("documentId", "7").param("treatmentDocumentId", "8")
            .param("values", "{\"ho_ten\":\"Nguyễn Văn Mẫu\"}"))
            .andReturn().getResponse();
        assertEquals(200, response.getStatus());
        assertTrue(response.getContentType().contains("application/vnd.openxmlformats-officedocument.wordprocessingml.document"));
        assertTrue(response.getHeader("Content-Disposition").contains("attachment"));
        try (XWPFDocument result = new XWPFDocument(new ByteArrayInputStream(response.getContentAsByteArray()))) {
            assertEquals("Họ và tên: NGUYỄN VĂN MẪU", result.getParagraphs().get(0).getText());
        }
    }
}
