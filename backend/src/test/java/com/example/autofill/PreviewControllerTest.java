package com.example.autofill;

import static org.junit.jupiter.api.Assertions.*;
import static org.mockito.ArgumentMatchers.any;
import static org.mockito.Mockito.*;

import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.test.web.servlet.request.MockMvcRequestBuilders;
import org.springframework.test.web.servlet.setup.MockMvcBuilders;

class PreviewControllerTest {
    @Test
    void previewsFullGeneratedDocumentAsPrivateInlinePdf() throws Exception {
        byte[] docx;
        try (var document = new XWPFDocument(); var output = new ByteArrayOutputStream()) {
            document.createParagraph().createRun().setText("Page one");
            document.createParagraph().setPageBreak(true);
            document.createParagraph().createRun().setText("Page two");
            document.write(output);
            docx = output.toByteArray();
        }
        var service = mock(PreviewService.class);
        byte[] pdf = "%PDF-1.7 test".getBytes(StandardCharsets.US_ASCII);
        when(service.convert(any())).thenReturn(pdf);
        var mvc = MockMvcBuilders.standaloneSetup(new PreviewController(service, new DocumentService())).build();
        var result = mvc.perform(MockMvcRequestBuilders.multipart("/api/preview")
            .file(new MockMultipartFile("document", "preview.docx", "application/octet-stream", docx)))
            .andReturn().getResponse();
        assertEquals(200, result.getStatus());
        assertEquals("application/pdf", result.getContentType());
        assertEquals("no-store", result.getHeader("Cache-Control"));
        assertTrue(result.getHeader("Content-Disposition").startsWith("inline"));
        assertArrayEquals(pdf, result.getContentAsByteArray());
        verify(service).convert(docx);
    }

    @Test
    void rejectsInvalidDocxWithoutStartingConverter() throws Exception {
        var service = mock(PreviewService.class);
        var mvc = MockMvcBuilders.standaloneSetup(new PreviewController(service, new DocumentService())).build();
        var response = mvc.perform(MockMvcRequestBuilders.multipart("/api/preview")
            .file(new MockMultipartFile("document", "preview.txt", "text/plain", new byte[] {1})))
            .andReturn().getResponse();
        assertEquals(400, response.getStatus());
        verifyNoInteractions(service);
    }

    @Test
    void convertsMultiplePagesWithInstalledOfficeWhenRequested() throws Exception {
        org.junit.jupiter.api.Assumptions.assumeTrue(Boolean.getBoolean("autofill.testPreview"));
        try (var doc = new XWPFDocument(); var output = new ByteArrayOutputStream()) {
            doc.createParagraph().createRun().setText("First page");
            doc.createParagraph().setPageBreak(true);
            doc.createParagraph().createRun().setText("Second page");
            doc.write(output);
            byte[] pdf = new PreviewService(System.getProperty("autofill.office", "soffice")).convert(output.toByteArray());
            assertTrue(pdf.length > 1000);
            assertTrue(new String(pdf, StandardCharsets.ISO_8859_1).contains("/Count 2"));
        }
    }
}
