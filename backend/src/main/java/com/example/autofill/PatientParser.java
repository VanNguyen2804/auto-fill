package com.example.autofill;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import java.io.ByteArrayInputStream;
import java.io.InputStreamReader;
import java.nio.charset.StandardCharsets;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.stream.StreamSupport;
import org.apache.commons.csv.CSVFormat;
import org.apache.commons.csv.CSVParser;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

@Service
public class PatientParser {
    private final ObjectMapper mapper;
    private static final Map<String, String> ALIASES = Map.ofEntries(
        Map.entry("ho_va_ten", "ho_ten"), Map.entry("ten_benh_nhan", "ho_ten"),
        Map.entry("ten", "ho_ten"), Map.entry("sinh_ngay", "ngay_sinh"),
        Map.entry("so_dien_thoai", "dien_thoai"), Map.entry("sdt", "dien_thoai"),
        Map.entry("chan_doan", "chan_doan_ban_dau"), Map.entry("bhyt", "so_the_bhyt"),
        Map.entry("gioi", "gioi_tinh"));

    public PatientParser(ObjectMapper mapper) { this.mapper = mapper; }

    public static String key(String source) {
        String plain = Normalizer.normalize(source == null ? "" : source, Normalizer.Form.NFD)
            .replaceAll("\\p{M}", "").toLowerCase().replace('đ', 'd');
        String normalized = plain.replaceAll("[^a-z0-9]+", "_").replaceAll("^_+|_+$", "");
        return ALIASES.getOrDefault(normalized, normalized);
    }

    public List<Map<String, String>> parse(MultipartFile file) throws Exception {
        if (file == null || file.isEmpty()) throw new IllegalArgumentException("Chọn file danh sách bệnh nhân");
        String name = file.getOriginalFilename() == null ? "" : file.getOriginalFilename().toLowerCase();
        byte[] bytes = file.getBytes();
        List<Map<String, String>> result = new ArrayList<>();
        if (name.endsWith(".json")) {
            JsonNode root = mapper.readTree(bytes);
            Iterable<JsonNode> items = root.isArray() ? root : List.of(root);
            for (JsonNode item : items) {
                if (!item.isObject()) throw new IllegalArgumentException("JSON phải là một bệnh nhân hoặc danh sách bệnh nhân");
                Map<String, String> row = new LinkedHashMap<>();
                item.fields().forEachRemaining(entry -> row.put(key(entry.getKey()), entry.getValue().asText("")));
                result.add(row);
            }
        } else if (name.endsWith(".csv")) {
            String csv = new String(bytes, StandardCharsets.UTF_8).replaceFirst("^\\uFEFF", "");
            try (CSVParser parsed = CSVParser.parse(csv, CSVFormat.DEFAULT.builder().setHeader().setSkipHeaderRecord(true).build())) {
                for (var record : parsed) {
                    Map<String, String> row = new LinkedHashMap<>();
                    record.toMap().forEach((header, value) -> row.put(key(header), value));
                    result.add(row);
                }
            }
        } else if (name.endsWith(".xlsx")) {
            try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(bytes))) {
                Sheet sheet = workbook.getSheetAt(0);
                Row header = sheet.getRow(sheet.getFirstRowNum());
                if (header == null) return result;
                DataFormatter formatter = new DataFormatter();
                for (int rowIndex = header.getRowNum() + 1; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
                    Row data = sheet.getRow(rowIndex);
                    if (data == null) continue;
                    Map<String, String> row = new LinkedHashMap<>();
                    for (int col = 0; col < header.getLastCellNum(); col++) {
                        String column = key(formatter.formatCellValue(header.getCell(col)));
                        if (!column.isBlank()) row.put(column, formatter.formatCellValue(data.getCell(col)));
                    }
                    if (row.values().stream().anyMatch(value -> !value.isBlank())) result.add(row);
                }
            }
        } else throw new IllegalArgumentException("Danh sách hỗ trợ .xlsx, .csv hoặc .json");
        return result;
    }
}
