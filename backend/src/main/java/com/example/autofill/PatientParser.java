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
import java.util.regex.Matcher;
import java.util.regex.Pattern;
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
    public record Column(String name, String label, List<String> mappedNames) {}
    public record ParsedPatients(List<Map<String, String>> rows, List<Column> columns) {}
    private final ObjectMapper mapper;
    private static final Map<String, String> ALIASES = Map.ofEntries(
        Map.entry("ho_va_ten", "ho_ten"), Map.entry("ten_benh_nhan", "ho_ten"),
        Map.entry("ho_va_ten_nguoi_benh", "ho_ten"), Map.entry("ho_ten_nguoi_benh", "ho_ten"),
        Map.entry("ngay_va_gio", "thoi_gian_kham"), Map.entry("ngay_gio", "thoi_gian_kham"),
        Map.entry("ten", "ho_ten"), Map.entry("benh_nhan", "ho_ten"),
        Map.entry("sinh_ngay", "ngay_sinh"), Map.entry("so_hsba", "so_luu_tru"),
        Map.entry("ma_bn", "ma_benh_nhan"), Map.entry("ngay_vao_vien", "thoi_gian_kham"),
        Map.entry("the_bhyt", "so_the_bhyt"), Map.entry("ma_icd", "ma_benh"),
        Map.entry("so_dien_thoai", "dien_thoai"), Map.entry("sdt", "dien_thoai"),
        Map.entry("chan_doan", "chan_doan_ban_dau"), Map.entry("bhyt", "so_the_bhyt"),
        Map.entry("gioi", "gioi_tinh"));
    private static final Pattern HOUSE_NUMBER = Pattern.compile(
        "^(?:Số(?:\\s+nhà)?\\s+)?(\\d+[\\p{L}]?(?:[/.-]\\d+[\\p{L}]?)*)\\s*(.*)$",
        Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE);

    public PatientParser(ObjectMapper mapper) { this.mapper = mapper; }

    public static String key(String source) {
        String plain = Normalizer.normalize(source == null ? "" : source, Normalizer.Form.NFD)
            .replaceAll("\\p{M}", "").toLowerCase().replace('đ', 'd');
        String normalized = plain.replaceAll("[^a-z0-9]+", "_").replaceAll("^_+|_+$", "");
        return normalized;
    }

    public List<Map<String, String>> parse(MultipartFile file) throws Exception {
        return parseWithColumns(file).rows();
    }

    public ParsedPatients parseWithColumns(MultipartFile file) throws Exception {
        if (file == null || file.isEmpty()) throw new IllegalArgumentException("Chọn file danh sách bệnh nhân");
        String name = file.getOriginalFilename() == null ? "" : file.getOriginalFilename().toLowerCase();
        byte[] bytes = file.getBytes();
        List<Map<String, String>> result = new ArrayList<>();
        Map<String, String> labels = new LinkedHashMap<>();
        if (name.endsWith(".json")) {
            JsonNode root = mapper.readTree(bytes);
            Iterable<JsonNode> items = root.isArray() ? root : List.of(root);
            for (JsonNode item : items) {
                if (!item.isObject()) throw new IllegalArgumentException("JSON phải là một bệnh nhân hoặc danh sách bệnh nhân");
                Map<String, String> row = new LinkedHashMap<>();
                item.fields().forEachRemaining(entry -> {
                    String column = key(entry.getKey());
                    labels.putIfAbsent(column, entry.getKey());
                    row.put(column, entry.getValue().asText(""));
                });
                result.add(row);
            }
        } else if (name.endsWith(".csv")) {
            String csv = new String(bytes, StandardCharsets.UTF_8).replaceFirst("^\\uFEFF", "");
            try (CSVParser parsed = CSVParser.parse(csv, CSVFormat.DEFAULT.builder().setHeader().setSkipHeaderRecord(true).build())) {
                parsed.getHeaderMap().keySet().forEach(header -> labels.putIfAbsent(key(header), header));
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
                if (header == null) return new ParsedPatients(result, List.of());
                DataFormatter formatter = new DataFormatter();
                for (int col = 0; col < header.getLastCellNum(); col++) {
                    String label = formatter.formatCellValue(header.getCell(col));
                    if (!key(label).isBlank()) labels.putIfAbsent(key(label), label);
                }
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
        for (Map<String, String> row : result) {
            ALIASES.forEach((source, target) -> {
                if (row.containsKey(source) && !row.containsKey(target)) row.put(target, row.get(source));
            });
            String diagnosis = row.get("chan_doan_ban_dau");
            if (diagnosis != null && !diagnosis.isBlank()) {
                if (row.getOrDefault("qua_trinh_benh_ly", "").isBlank()) row.put("qua_trinh_benh_ly", diagnosis);
                if (row.getOrDefault("benh_su", "").isBlank()) row.put("benh_su", diagnosis);
            }
            splitAddress(row);
            putIfBlank(row, "quoc_tich", "Việt Nam");
        }
        return new ParsedPatients(result, labels.entrySet().stream()
            .map(entry -> new Column(entry.getKey(), entry.getValue(), mappedNames(entry.getKey()))).toList());
    }

    private static List<String> mappedNames(String source) {
        if (source.equals("dia_chi"))
            return List.of("dia_chi", "so_nha", "duong", "thon_pho", "xa_phuong", "quan_huyen", "tinh_thanh");
        if (source.equals("chan_doan") || source.equals("chan_doan_ban_dau"))
            return List.of(source, "chan_doan_ban_dau", "qua_trinh_benh_ly", "benh_su");
        String alias = ALIASES.get(source);
        return alias == null ? List.of(source) : List.of(source, alias);
    }

    private static void splitAddress(Map<String, String> row) {
        String address = row.get("dia_chi");
        if (address == null || address.isBlank()) return;
        List<String> streetParts = new ArrayList<>();
        for (String rawPart : address.split(",")) {
            String part = rawPart.trim();
            if (part.isEmpty()) continue;
            String normalized = key(part);
            if (normalized.startsWith("xa_") || normalized.startsWith("phuong_"))
                putIfBlank(row, "xa_phuong", part);
            else if (normalized.startsWith("quan_") || normalized.startsWith("huyen_") || normalized.startsWith("thi_xa_"))
                putIfBlank(row, "quan_huyen", part);
            else if (normalized.startsWith("thanh_pho_") || normalized.startsWith("tinh_"))
                putIfBlank(row, "tinh_thanh", part);
            else streetParts.add(part);
        }
        if (streetParts.isEmpty()) return;
        Matcher house = HOUSE_NUMBER.matcher(streetParts.get(0));
        if (house.matches()) {
            putIfBlank(row, "so_nha", house.group(1));
            if (house.group(2).isBlank()) streetParts.remove(0);
            else streetParts.set(0, house.group(2).trim());
        }
        if (!streetParts.isEmpty()) {
            String street = String.join(", ", streetParts);
            putIfBlank(row, "duong", street);
            putIfBlank(row, "thon_pho", street);
        }
    }

    private static void putIfBlank(Map<String, String> row, String name, String value) {
        if (row.getOrDefault(name, "").isBlank()) row.put(name, value);
    }
}
