package com.example.autofill;

import static org.junit.jupiter.api.Assertions.assertEquals;

import com.fasterxml.jackson.databind.ObjectMapper;
import java.io.ByteArrayOutputStream;
import java.util.List;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.springframework.mock.web.MockMultipartFile;

class PatientParserTest {
    @Test
    void readsColumnsFromProvidedSpreadsheetLayout() throws Exception {
        String[] headers = {"Mã BN", "Số HSBA", "Bệnh nhân", "Ngày sinh", "Giới tính",
            "Địa chỉ", "Ngày vào viện", "Thẻ BHYT", "Mã ICD", "Chẩn đoán", "Hướng điều trị"};
        String[] values = {"BNTEST001", "HSBA-001", "Nguyễn Văn Mẫu", "01/01/1990", "Nam",
            "Số 01, Xã Mẫu, Thành Phố Mẫu", "10/12/2026", "TEST-BHYT-001", "J02.9", "Viêm họng", "Theo dõi"};
        byte[] bytes;
        try (XSSFWorkbook workbook = new XSSFWorkbook(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            var sheet = workbook.createSheet("Danh sách");
            var headerRow = sheet.createRow(0);
            var dataRow = sheet.createRow(1);
            for (int i = 0; i < headers.length; i++) {
                headerRow.createCell(i).setCellValue(headers[i]);
                dataRow.createCell(i).setCellValue(values[i]);
            }
            workbook.write(output);
            bytes = output.toByteArray();
        }
        var file = new MockMultipartFile("file", "danhsach.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", bytes);
        var parsed = new PatientParser(new ObjectMapper()).parseWithColumns(file);
        var row = parsed.rows().get(0);
        assertEquals(11, parsed.columns().size());
        assertEquals("Mã BN", parsed.columns().get(0).label());
        assertEquals("Hướng điều trị", parsed.columns().get(10).label());
        assertEquals("Nguyễn Văn Mẫu", row.get("ho_ten"));
        assertEquals("Nguyễn Văn Mẫu", row.get("benh_nhan"));
        assertEquals("HSBA-001", row.get("so_luu_tru"));
        assertEquals("01", row.get("so_nha"));
        assertEquals("Việt Nam", row.get("quoc_tich"));
        assertEquals("Xã Mẫu", row.get("xa_phuong"));
        assertEquals("Thành Phố Mẫu", row.get("tinh_thanh"));
        assertEquals(List.of("dia_chi", "so_nha", "duong", "thon_pho", "xa_phuong", "quan_huyen", "tinh_thanh"),
            parsed.columns().get(5).mappedNames());
        assertEquals("10/12/2026", row.get("thoi_gian_kham"));
        assertEquals("TEST-BHYT-001", row.get("so_the_bhyt"));
        assertEquals("J02.9", row.get("ma_benh"));
        assertEquals("Viêm họng", row.get("qua_trinh_benh_ly"));
        assertEquals("Viêm họng", row.get("benh_su"));
        assertEquals(List.of("chan_doan", "chan_doan_ban_dau", "qua_trinh_benh_ly", "benh_su"),
            parsed.columns().get(9).mappedNames());
        assertEquals("Theo dõi", row.get("huong_dieu_tri"));
    }

    @Test
    void keepsHistoryProvidedSeparatelyFromDiagnosis() throws Exception {
        var file = new MockMultipartFile("file", "patients.json", "application/json",
            "{\"Chẩn đoán\":\"Viêm họng\",\"Quá trình bệnh lý\":\"Đau họng hai ngày\",\"Bệnh sử\":\"Sốt từ hôm qua\"}".getBytes(java.nio.charset.StandardCharsets.UTF_8));
        var row = new PatientParser(new ObjectMapper()).parseWithColumns(file).rows().get(0);
        assertEquals("Viêm họng", row.get("chan_doan_ban_dau"));
        assertEquals("Đau họng hai ngày", row.get("qua_trinh_benh_ly"));
        assertEquals("Sốt từ hôm qua", row.get("benh_su"));
    }

    @Test
    void splitsHouseNumberAndStreetFromAddress() throws Exception {
        var file = new MockMultipartFile("file", "patients.json", "application/json",
            "{\"Địa chỉ\":\"18A Lương Đình Của, Xã Dầu Tiếng\"}".getBytes(java.nio.charset.StandardCharsets.UTF_8));
        var row = new PatientParser(new ObjectMapper()).parseWithColumns(file).rows().get(0);
        assertEquals("18A", row.get("so_nha"));
        assertEquals("Lương Đình Của", row.get("duong"));
        assertEquals("Lương Đình Của", row.get("thon_pho"));
        assertEquals("Xã Dầu Tiếng", row.get("xa_phuong"));
        assertEquals("Việt Nam", row.get("quoc_tich"));
    }

    @Test
    void preservesExplicitHouseNumberStreetAndNationality() throws Exception {
        var file = new MockMultipartFile("file", "patients.json", "application/json",
            "{\"Địa chỉ\":\"18A Lương Đình Của, Xã Dầu Tiếng\",\"Số nhà\":\"20\",\"Đường\":\"Đường khác\",\"Quốc tịch\":\"Hoa Kỳ\"}".getBytes(java.nio.charset.StandardCharsets.UTF_8));
        var row = new PatientParser(new ObjectMapper()).parseWithColumns(file).rows().get(0);
        assertEquals("20", row.get("so_nha"));
        assertEquals("Đường khác", row.get("duong"));
        assertEquals("Hoa Kỳ", row.get("quoc_tich"));
    }
}
