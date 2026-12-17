package com.example.autofill;

import static org.junit.jupiter.api.Assertions.*;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.Map;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;
import org.springframework.mock.web.MockMultipartFile;

class DocumentServiceTest {
    @Test
    void removesCapitalizedRevisitContinuationAfterDiagnosisAndKeepsDots() throws Exception {
        for (String duplicate : java.util.List.of("Tái khám", "Tái Khám", "TÁI KHÁM")) {
            try (var doc = new XWPFDocument()) {
                doc.createParagraph().createRun().setText("1. Quá trình bệnh lý:........");
                doc.createParagraph().createRun().setText("........" + duplicate + "........");
                doc.createParagraph().createRun().setText("2. Tiền sử bệnh:");
                try (var filled = service.open(service.generate(doc, Map.of("chan_doan_ban_dau", "Viêm họng")))) {
                    assertEquals("1. Quá trình bệnh lý: Viêm họng tái khám ........", filled.getParagraphs().get(0).getText());
                    assertEquals("................", filled.getParagraphs().get(1).getText());
                }
            }
        }
    }
    @Test
    void fillsTreatmentDiagnosisLabelWithOrWithoutColonAndKeepsDots() throws Exception {
        for (String label : java.util.List.of("Chẩn đoán", "Chẩn đoán:", "Chẩn đoán: ........")) {
            byte[] medical;
            byte[] treatment;
            try (var doc = new XWPFDocument(); var out = new ByteArrayOutputStream()) {
                doc.createParagraph().createRun().setText("Bệnh án");
                doc.write(out);
                medical = out.toByteArray();
            }
            try (var doc = new XWPFDocument(); var out = new ByteArrayOutputStream()) {
                doc.createParagraph().createRun().setText(label);
                doc.write(out);
                treatment = out.toByteArray();
            }
            for (String key : java.util.List.of("chan_doan", "chan_doan_ban_dau")) {
                try (var result = service.open(service.generateCombined(medical, treatment, Map.of(key, "Viêm họng")))) {
                    String text = result.getParagraphs().get(2).getText();
                    assertTrue(text.contains("Viêm họng"));
                    if (label.contains("........")) assertTrue(text.contains("........"));
                }
            }
        }
    }
    @Test
    void removesEmptyMedicalTailAndRetainsItsLastContentSection() throws Exception {
        byte[] medical;
        byte[] treatment;
        try (var doc = new XWPFDocument(); var out = new ByteArrayOutputStream()) {
            doc.createParagraph().createRun().setText("Bệnh án");
            var end = doc.createParagraph().getCTP().addNewPPr().addNewSectPr();
            end.addNewType().setVal(org.openxmlformats.schemas.wordprocessingml.x2006.main.STSectionMark.CONTINUOUS);
            end.addNewCols().setNum(java.math.BigInteger.ONE);
            doc.createParagraph();
            doc.getDocument().getBody().addNewSectPr().addNewCols().setNum(java.math.BigInteger.TWO);
            doc.write(out);
            medical = out.toByteArray();
        }
        try (var doc = new XWPFDocument(); var out = new ByteArrayOutputStream()) {
            doc.createParagraph().createRun().setText("Tờ điều trị");
            doc.write(out);
            treatment = out.toByteArray();
        }
        try (var doc = service.open(service.generateCombined(medical, treatment, Map.of()))) {
            assertEquals(3, doc.getParagraphs().size());
            var boundary = doc.getParagraphs().get(1).getCTP().getPPr().getSectPr();
            assertEquals(java.math.BigInteger.ONE, boundary.getCols().getNum());
            assertEquals("continuous", boundary.getType().getVal().toString());
            assertEquals("nextPage", doc.getDocument().getBody().getSectPr().getType().getVal().toString());
        }
    }
    @Test
    void combiningPreservesMedicalColumnsAndParagraphLayout() throws Exception {
        byte[] medical;
        byte[] treatment;
        String paragraphProperties;
        try (var doc = new XWPFDocument(); var out = new ByteArrayOutputStream()) {
            var paragraph = doc.createParagraph();
            paragraph.createRun().setText("BỆNH ÁN NGOẠI TRÚ");
            paragraph.setAlignment(org.apache.poi.xwpf.usermodel.ParagraphAlignment.CENTER);
            paragraph.setSpacingAfter(120);
            var section = paragraph.getCTP().getPPr().addNewSectPr();
            section.addNewCols().setNum(java.math.BigInteger.valueOf(3));
            paragraphProperties = paragraph.getCTP().getPPr().xmlText();
            doc.write(out);
            medical = out.toByteArray();
        }
        try (var doc = new XWPFDocument(); var out = new ByteArrayOutputStream()) {
            var paragraph = doc.createParagraph();
            paragraph.createRun().setText("Họ và tên người bệnh: {{ho_ten}}");
            paragraph.setAlignment(org.apache.poi.xwpf.usermodel.ParagraphAlignment.BOTH);
            doc.write(out);
            treatment = out.toByteArray();
        }
        try (var result = service.open(service.generateCombined(medical, treatment, Map.of("ho_ten", "Nguyễn Văn A")))) {
            var first = result.getParagraphs().get(0);
            assertEquals(120, first.getSpacingAfter());
            assertEquals(org.apache.poi.xwpf.usermodel.ParagraphAlignment.CENTER, first.getAlignment());
            assertEquals(java.math.BigInteger.valueOf(3), first.getCTP().getPPr().getSectPr().getCols().getNum());
            assertEquals(org.apache.poi.xwpf.usermodel.ParagraphAlignment.LEFT,
                result.getParagraphs().get(2).getAlignment());
        }
    }
    @Test
    void fillsTextBoxTokensWithoutDomLevelThreeCalls() throws Exception {
        try (var document = new XWPFDocument()) {
            document.getDocument().getBody().addNewP().set(
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP.Factory.parse("""
                <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml">
                  <w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>Mã: {{ma_benh_nhan}}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>
                </w:p>
                """));
            try (var filled = service.open(service.generate(document, Map.of("ma_benh_nhan", "BN123")))) {
                assertTrue(filled.getDocument().xmlText().contains("BN123"));
                assertFalse(filled.getDocument().xmlText().contains("{{ma_benh_nhan}}"));
            }
        }
    }
    @Test
    void combinesUploadedTemplatesWhenProvided() throws Exception {
        String medical = System.getProperty("medicalTemplate");
        String treatment = System.getProperty("treatmentTemplate");
        org.junit.jupiter.api.Assumptions.assumeTrue(medical != null && treatment != null);
        try (var baseline = service.open(java.nio.file.Files.readAllBytes(java.nio.file.Path.of(medical)))) {
            java.nio.file.Files.write(java.nio.file.Path.of("target/medical-baseline.docx"), service.generate(baseline,
                Map.of("ho_ten", "Nguyễn Văn A", "tuoi", "51", "ma_benh_nhan", "BN123", "so_luu_tru", "HS456")));
        }
        byte[] result = service.generateCombined(java.nio.file.Files.readAllBytes(java.nio.file.Path.of(medical)),
            java.nio.file.Files.readAllBytes(java.nio.file.Path.of(treatment)),
            Map.of("ho_ten", "Nguyễn Văn A", "tuoi", "51", "ma_benh_nhan", "BN123", "so_luu_tru", "HS456"));
        java.nio.file.Files.write(java.nio.file.Files.createTempFile(java.nio.file.Path.of("target"), "combined-check-", ".docx"), result);
        try (var doc = service.open(result)) {
            assertTrue(doc.getDocument().xmlText().contains("TỜ ĐIỀU TRỊ"));
        }
    }
    @Test
    void combinesTreatmentTablesAndStylesAfterMedicalDocument() throws Exception {
        byte[] medical;
        try (var doc = new XWPFDocument(); var out = new ByteArrayOutputStream()) {
            doc.createParagraph().createRun().setText("Bệnh án {{ho_ten}}");
            doc.write(out);
            medical = out.toByteArray();
        }
        try (var stream = getClass().getResourceAsStream("/templates/treatment.docx");
             var result = service.open(service.generateCombined(medical, stream.readAllBytes(),
                 Map.of("ho_ten", "Nguyễn Văn A", "ma_benh_nhan", "BN123")))) {
            assertEquals("Bệnh án NGUYỄN VĂN A", result.getParagraphs().get(0).getText());
            assertTrue(result.getTables().size() >= 2);
            assertTrue(result.getDocument().xmlText().contains("BN123"));
            assertTrue(result.getDocument().xmlText().contains("DIỄN TIẾN BỆNH"));
            assertFalse(result.getDocument().xmlText().contains("PHIẾU ĐIỀU TRỊ"));
            assertFalse(result.getDocument().xmlText().contains("Tờ số:"));
            assertTrue(result.getDocument().xmlText().contains("nextPage"));
            var nameLine = result.getParagraphs().stream()
                .filter(p -> p.getText().contains("Họ và tên người bệnh:")).findFirst().orElseThrow();
            assertEquals(org.apache.poi.xwpf.usermodel.ParagraphAlignment.LEFT, nameLine.getAlignment());
        }
    }
    @Test
    void fillsTreatmentFromExcelColumnLabels() throws Exception {
        byte[] excel;
        try (var workbook = new org.apache.poi.xssf.usermodel.XSSFWorkbook(); var out = new ByteArrayOutputStream()) {
            var sheet = workbook.createSheet();
            var header = sheet.createRow(0);
            var row = sheet.createRow(1);
            String[] labels = {"MÃ BN", "SỐ HSBA", "Họ và tên người bệnh", "Tuổi", "Ngày và giờ", "Giới tính"};
            String[] data = {"10010940", "26045826", "Nguyễn Thị Mai", "51", "17/12/2026 10:08", "Nữ"};
            for (int i = 0; i < labels.length; i++) {
                header.createCell(i).setCellValue(labels[i]);
                row.createCell(i).setCellValue(data[i]);
            }
            workbook.write(out);
            excel = out.toByteArray();
        }
        var parser = new PatientParser(new com.fasterxml.jackson.databind.ObjectMapper());
        var rows = parser.parse(new MockMultipartFile("file", "patients.xlsx", "application/octet-stream", excel));
        try (var stream = getClass().getResourceAsStream("/templates/treatment.docx");
             var template = service.open(stream.readAllBytes());
             var filled = service.open(service.generate(template, rows.get(0)))) {
            String xml = filled.getDocument().xmlText();
            for (String value : java.util.List.of("10010940", "26045826", "NGUYỄN THỊ MAI", "51", "17/12/2026 10:08", "Nữ"))
                assertTrue(xml.contains(value), value);
            assertTrue(xml.contains("noWrap"));
            assertFalse(xml.contains("{{"));
        }
    }
    @Test
    void treatmentTemplateIsCleanAndFillsPatientIncludingTextBoxes() throws Exception {
        try (var stream = getClass().getResourceAsStream("/templates/treatment.docx");
             var document = service.open(stream.readAllBytes())) {
            String xml = document.getDocument().xmlText();
            for (String old : java.util.List.of("HỒ THỊ MAI", "10010940", "26045826", "07/10/26",
                    "Bệnh tăng huyết áp")) assertFalse(xml.contains(old), old);
            assertFalse(xml.contains("w:highlight"));
            assertFalse(xml.contains("FFFF00"));
            assertTrue(service.fields(document).stream().anyMatch(field -> field.name().equals("ma_benh_nhan")));
            int tables = document.getTables().size();
            try (var filled = service.open(service.generate(document, Map.of(
                    "ho_ten", "Nguyễn Văn A", "ma_benh_nhan", "BN123", "so_luu_tru", "HS456",
                    "chan_doan_ban_dau", "Viêm họng", "dien_tien_benh", "Diễn tiến mới")))) {
                String result = filled.getDocument().xmlText();
                assertTrue(result.contains("BN123"));
                assertTrue(result.contains("HS456"));
                assertTrue(result.contains("NGUYỄN VĂN A"));
                assertTrue(result.contains("Tiếp xúc tốt"));
                assertFalse(result.contains("{{"));
                assertEquals(tables, filled.getTables().size());
            }
        }
    }
    @Test
    void fillsDiseaseHistoryWithDiagnosisAndFollowUpAndKeepsDots() throws Exception {
        for (String field : java.util.List.of("chan_doan", "chan_doan_ban_dau")) {
            try (var document = new XWPFDocument()) {
                document.createParagraph().createRun().setText("1. Quá trình bệnh lý:................");
                document.createParagraph().createRun().setText("........................");
                try (var filled = service.open(service.generate(document, Map.of(field, "Viêm họng")))) {
                    assertEquals("1. Quá trình bệnh lý: Viêm họng tái khám ................",
                        filled.getParagraphs().get(0).getText());
                    assertEquals("........................", filled.getParagraphs().get(1).getText());
                }
            }
            try (var document = new XWPFDocument()) {
                document.createParagraph().createRun().setText("........{{qua_trinh_benh_ly}}........");
                try (var filled = service.open(service.generate(document, Map.of(field, "Viêm họng")))) {
                    assertEquals("........Viêm họng tái khám........", filled.getParagraphs().get(0).getText());
                }
            }
        }
    }
    @Test
    void fillsPersonalHistoryWithDiagnosis() throws Exception {
        for (String history : java.util.List.of("", "Hen phế quản")) {
            try (var document = new XWPFDocument()) {
                document.createParagraph().createRun().setText("2. Tiền sử bệnh:");
                document.createParagraph().createRun().setText("Bản thân:........");
                try (var filled = service.open(service.generate(document, Map.of(
                        "chan_doan_ban_dau", "Viêm họng", "tien_su_ban_than", history)))) {
                    assertEquals("Bản thân: Viêm họng ........",
                        filled.getParagraphs().get(1).getText());
                }
            }
        }
    }
    @Test
    void fillsExplicitHistoryTokenWithoutAlsoFillingDottedLabel() throws Exception {
        try (var document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("1. Quá trình bệnh lý:..............");
            document.createParagraph().createRun().setText("........{{qua_trinh_benh_ly}}........");
            try (var filled = service.open(service.generate(document, Map.of()))) {
                assertEquals("1. Quá trình bệnh lý:..............", filled.getParagraphs().get(0).getText());
                assertEquals("........Tái khám........", filled.getParagraphs().get(1).getText());
            }
        }
    }
    @Test
    void dividesHealthCardIntoFiveBoxesWithoutLosingDigits() {
        var parts = DocumentService.healthCardParts("tn 47951960258537702025");
        assertEquals(java.util.List.of("TN", "47951", "96025", "85377", "02025"), parts);
        var uneven = DocumentService.healthCardParts("GD4010123456789");
        assertEquals(5, uneven.size());
        assertEquals("GD4010123456789", String.join("", uneven));
        assertTrue(uneven.subList(1, 5).stream().allMatch(part -> part.length() >= 3 && part.length() <= 4));
    }

    @Test
    void removesExistingDefaultOnHistoryContinuationAndKeepsVisitReason() throws Exception {
        try (var document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("II. LÝ DO VÀO VIỆN:........");
            document.createParagraph().createRun().setText("III. HỎI BỆNH:");
            document.createParagraph().createRun().setText("1. Quá trình bệnh lý:........");
            document.createParagraph().createRun().setText("........Tái khám........");
            document.createParagraph().createRun().setText("2. Tiền sử bệnh:");
            try (var filled = service.open(service.generate(document, Map.of()))) {
                assertTrue(filled.getParagraphs().get(0).getText().contains("Tái khám"));
                assertTrue(filled.getParagraphs().get(2).getText().contains("Tái khám"));
                assertEquals("................", filled.getParagraphs().get(3).getText());
            }
        }
    }
    @Test
    void keepsDottedWritingSpaceAfterDefaultVisitReason() throws Exception {
        try (var document = new XWPFDocument()) {
            document.createParagraph().createRun().setText("II. LÝ DO VÀO VIỆN :........................");
            try (var filled = service.open(service.generate(document, Map.of()))) {
                assertEquals("II. LÝ DO VÀO VIỆN : Tái khám ........................",
                    filled.getParagraphs().get(0).getText());
            }
        }
    }
    private final DocumentService service = new DocumentService();

    @Test
    void usesTimesNewRoman11RegularForValuesAndKeepsLabelFormatting() throws Exception {
        try (var document = new XWPFDocument()) {
            var label = document.createParagraph().createRun();
            label.setFontFamily("Arial");
            label.setFontSize(14);
            label.setBold(true);
            label.setItalic(true);
            label.setText("Name: {{ho_ten}}");
            try (var filled = service.open(service.generate(document, Map.of("ho_ten", "Alice")))) {
                var runs = filled.getParagraphs().get(0).getRuns();
                assertEquals("Arial", runs.get(0).getFontFamily());
                assertTrue(runs.get(0).isBold());
                var value = runs.stream().filter(r -> r.text().contains("ALICE")).findFirst().orElseThrow();
                assertEquals("Times New Roman", value.getFontFamily());
                assertEquals(11.0, value.getFontSizeAsDouble());
                assertFalse(value.isBold());
                assertFalse(value.isItalic());
            }
        }
    }

    @Test
    void formatsVisitTimeIn24HoursAndPreservesTabsAndDrawings() throws Exception {
        for (var entry : Map.of("12:05 AM", "00:05", "12:05 PM", "12:05", "2:30:15 PM", "14:30:15").entrySet()) {
            try (var doc = new XWPFDocument()) {
                var p = doc.createParagraph();
                p.createRun().setText("Name: {{ho_ten}}");
                p.createRun().addTab();
                p.createRun().setText("Time: {{thoi_gian_kham}}");
                try (var filled = service.open(service.generate(doc, Map.of("ho_ten", "Alice", "thoi_gian_kham", entry.getKey())))) {
                    assertEquals("Name: ALICE\tTime: " + entry.getValue(), filled.getParagraphs().get(0).getText());
                    assertEquals(1, filled.getParagraphs().get(0).getRuns().stream().mapToInt(r -> r.getCTR().sizeOfTabArray()).sum());
                }
            }
        }
    }

    @Test
    void checksProvidedTemplateWhenRequested() throws Exception {
        String path = System.getProperty("autofill.template");
        org.junit.jupiter.api.Assumptions.assumeTrue(path != null);
        var parser = new PatientParser(new com.fasterxml.jackson.databind.ObjectMapper());
        var rows = parser.parse(new MockMultipartFile("patients", "patients.xlsx", "application/octet-stream",
            java.nio.file.Files.readAllBytes(java.nio.file.Path.of(System.getProperty("autofill.patients")))));
        try (var document = service.open(java.nio.file.Files.readAllBytes(java.nio.file.Path.of(path)))) {
            String ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            int tabs = ((org.w3c.dom.Element) document.getDocument().getBody().getDomNode()).getElementsByTagNameNS(ns, "tab").getLength();
            byte[] result = service.generate(document, rows.get(0));
            java.nio.file.Files.write(java.nio.file.Path.of(System.getProperty("autofill.output")), result);
            try (var filled = service.open(result)) {
                assertFalse(filled.getParagraphs().stream().anyMatch(p -> p.getText().matches(".*(?:AM|PM).*")));
                String xml = filled.getDocument().xmlText();
                assertTrue(xml.contains("txbxContent"));
                assertEquals(tabs, ((org.w3c.dom.Element) filled.getDocument().getBody().getDomNode()).getElementsByTagNameNS(ns, "tab").getLength());
                assertFalse(filled.getParagraphs().stream().anyMatch(p -> p.getText().contains("Sinh ngày: " + rows.get(0).get("ngay_sinh"))));
            }
        }
    }

    @Test
    void marksOnlyMatchingGenderPictureWithoutChangingSharedImages() throws Exception {
        var image = new java.awt.image.BufferedImage(20, 20, java.awt.image.BufferedImage.TYPE_INT_RGB);
        var graphics = image.createGraphics();
        graphics.setColor(java.awt.Color.WHITE); graphics.fillRect(0, 0, 20, 20);
        graphics.setColor(java.awt.Color.BLACK); graphics.drawRect(0, 0, 19, 19); graphics.dispose();
        var output = new ByteArrayOutputStream();
        javax.imageio.ImageIO.write(image, "png", output);
        byte[] blank = output.toByteArray();
        for (String gender : new String[] {"Nam", "N\u1eef", "", "unknown"}) {
            try (XWPFDocument document = new XWPFDocument()) {
                var paragraph = document.createParagraph();
                paragraph.createRun().setText("3. Gi\u1edbi: 1. Nam 2. N\u1eef");
                for (int i = 0; i < 2; i++) paragraph.createRun().addPicture(new ByteArrayInputStream(blank),
                    XWPFDocument.PICTURE_TYPE_PNG, "box.png", 192405, 192404);
                document.createParagraph().createRun().addPicture(new ByteArrayInputStream(blank),
                    XWPFDocument.PICTURE_TYPE_PNG, "other.png", 192405, 192404);
                try (XWPFDocument filled = service.open(service.generate(document, Map.of("gioi_tinh", gender)))) {
                    var runs = filled.getParagraphs().get(0).getRuns();
                    for (int i = 0; i < 2; i++) {
                        byte[] actual = runs.get(i + 1).getEmbeddedPictures().get(0).getPictureData().getData();
                        boolean selected = gender.equals("Nam") && i == 0 || gender.equals("N\u1eef") && i == 1;
                        assertEquals(!selected, java.util.Arrays.equals(blank, actual));
                    }
                    assertArrayEquals(blank, filled.getParagraphs().get(1).getRuns().get(0)
                        .getEmbeddedPictures().get(0).getPictureData().getData());
                }
            }
        }
    }

    @Test
    void alignsYearToLastFourCellsAndDayMonthToFirstFour() throws Exception {
        for (int count : new int[] {6, 8}) {
            for (String date : new String[] {"1990", "2/3/1990"}) {
                try (XWPFDocument document = new XWPFDocument()) {
                    String ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                    String cells = "<w:tc><w:tcPr><w:tcW w:w='312'/></w:tcPr><w:p/></w:tc>".repeat(count);
                    String xml = "<w:r xmlns:w='" + ns + "'><w:pict><w:txbxContent><w:tbl><w:tr>" + cells
                        + "</w:tr></w:tbl><w:p/></w:txbxContent></w:pict></w:r>";
                    document.createParagraph().getCTP().addNewR().set(
                        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTR.Factory.parse(xml));
                    try (XWPFDocument filled = service.open(service.generate(document, Map.of("ngay_sinh", date)))) {
                        var nodes = ((org.w3c.dom.Element) filled.getDocument().getDomNode()).getElementsByTagNameNS(ns, "tc");
                        StringBuilder actual = new StringBuilder();
                        for (int i = 0; i < nodes.getLength(); i++) {
                            var texts = ((org.w3c.dom.Element) nodes.item(i)).getElementsByTagNameNS(ns, "t");
                            actual.append(texts.getLength() == 0 ? " " : texts.item(0).getFirstChild().getNodeValue());
                        }
                        assertEquals(date.equals("1990") ? " ".repeat(count - 4) + "1990"
                            : count == 8 ? "02031990" : "0203  ", actual.toString());
                    }
                }
            }
        }
    }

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
                assertTrue(text.contains("NGUYỄN VĂN A"));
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
                assertEquals("Bệnh nhân: NGUYỄN VĂN A; chẩn đoán: Viêm họng", filled.getParagraphs().get(0).getText());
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
                assertEquals("Họ tên: NGUYỄN VĂN A", filled.getParagraphs().get(0).getText());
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
                assertTrue(filled.getParagraphs().get(2).getText().contains("Họ và tên (In hoa): NGUYỄN VĂN A"));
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
                assertEquals("Họ và tên (In hoa): NGUYỄN VĂN A", filled.getParagraphs().get(0).getText());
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
