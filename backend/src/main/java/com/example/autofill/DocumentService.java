package com.example.autofill;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

@Service
public class DocumentService {
    public record Field(String name, String label) {}
    private static final Pattern TOKEN = Pattern.compile("\\{\\{\\s*([a-zA-Z][a-zA-Z0-9_]*)\\s*}}", Pattern.UNICODE_CASE);
    private static final Map<String, String> LABELS = new LinkedHashMap<>();
    private static final Map<String, String> ANCHORS = new LinkedHashMap<>();
    static {
        String[][] labels = {
            {"benh_vien","Bệnh viện"},{"khoa","Khoa"},{"so_ngoai_tru","Số ngoại trú"},{"so_luu_tru","Số lưu trữ"},
            {"ho_ten","Họ và tên"},{"ngay_sinh","Ngày sinh"},{"tuoi","Tuổi"},{"gioi_tinh","Giới tính"},
            {"nghe_nghiep","Nghề nghiệp"},{"dan_toc","Dân tộc"},{"quoc_tich","Quốc tịch"},
            {"so_nha","Số nhà"},{"thon_pho","Thôn, phố"},{"xa_phuong","Xã, phường"},{"quan_huyen","Quận, huyện"},
            {"tinh_thanh","Tỉnh, thành phố"},{"noi_lam_viec","Nơi làm việc"},{"doi_tuong","Đối tượng"},
            {"bhyt_den_ngay","BHYT đến ngày"},{"so_the_bhyt","Số thẻ BHYT"},{"nguoi_nha","Người nhà cần báo tin"},
            {"dien_thoai","Điện thoại"},{"thoi_gian_kham","Thời gian khám"},
            {"chan_doan_gioi_thieu","Chẩn đoán nơi giới thiệu"},{"hinh_thuc_den","Hình thức đến"},
            {"ly_do_vao_vien","Lý do vào viện"},{"qua_trinh_benh_ly","Quá trình bệnh lý"},
            {"tien_su_ban_than","Tiền sử bản thân"},{"tien_su_gia_dinh","Tiền sử gia đình"},
            {"kham_toan_than","Khám toàn thân"},{"kham_cac_bo_phan","Khám các bộ phận"},
            {"mach","Mạch"},{"nhiet_do","Nhiệt độ"},{"huyet_ap","Huyết áp"},{"nhip_tho","Nhịp thở"},
            {"can_nang","Cân nặng"},{"tom_tat_can_lam_sang","Tóm tắt cận lâm sàng"},
            {"chan_doan_ban_dau","Chẩn đoán ban đầu"},{"da_xu_ly","Đã xử lý"},
            {"chan_doan_ra_vien","Chẩn đoán ra viện"},{"ma_benh","Mã bệnh"},
            {"dieu_tri_tu_ngay","Điều trị từ ngày"},{"dieu_tri_den_ngay","Điều trị đến ngày"},
            {"giam_doc","Giám đốc bệnh viện"},{"bac_si_kham","Bác sĩ khám bệnh"},
            {"dien_bien_lam_sang","Diễn biến lâm sàng"},{"xet_nghiem_chan_doan","Xét nghiệm chẩn đoán"},
            {"benh_chinh","Bệnh chính"},{"benh_kem_theo","Bệnh kèm theo"},
            {"phuong_phap_dieu_tri","Phương pháp điều trị"},
            {"tinh_trang_ra_vien","Tình trạng ra viện"},{"huong_dieu_tri","Hướng điều trị"},
            {"bac_si_dieu_tri","Bác sĩ điều trị"}
        };
        for (String[] pair : labels) LABELS.put(pair[0], pair[1]);
        String[][] anchors = {
            {"benh_vien","Bệnh viện:"},{"khoa","KHOA:"},{"so_ngoai_tru","Số ngoại trú:"},
            {"so_luu_tru","Số lưu trữ:"},{"ho_ten","Họ và tên (In hoa) :"},
            {"nghe_nghiep","Nghề nghiệp:"},{"dan_toc","Dân tộc:"},{"quoc_tich","Ngoại kiều:"},
            {"so_nha","Số nhà "},{"thon_pho","Thôn, phố"},{"xa_phuong","Xã, phường:"},
            {"quan_huyen","Huyện (Q,Tx)"},{"tinh_thanh","Tỉnh, thành phố"},
            {"noi_lam_viec","Nơi làm việc:"},{"nguoi_nha","Họ tên, địa chỉ người nhà khi cần báo tin:"},
            {"dien_thoai","Điện thoại số :"},{"chan_doan_gioi_thieu","Chẩn đoán của nơi giới thiệu"},
            {"ly_do_vao_vien","LÝ DO VÀO VIỆN :"},{"qua_trinh_benh_ly","Quá trình bệnh lý:"},
            {"tien_su_ban_than","Bản thân:"},{"tien_su_gia_dinh","Gia đình :"},
            {"kham_toan_than","Toàn thân:"},{"kham_cac_bo_phan","Các bộ phận :"},
            {"mach","Mạch"},{"nhiet_do","Nhiệt độ"},{"nhip_tho","Nhịp thở"},
            {"can_nang","Cân nặng"},{"tom_tat_can_lam_sang","Tóm tắt kết quả cận lâm sàng:"},
            {"chan_doan_ban_dau","Chẩn đoán ban đầu :"},{"da_xu_ly","Đã xử lý (thuốc, chăm sóc):"},
            {"chan_doan_ra_vien","Chẩn đoán khi ra viện: "},
            {"benh_chinh","Bệnh chính :"},{"benh_kem_theo","Bệnh kèm theo (nếu có) :"},
            {"phuong_phap_dieu_tri","Phương pháp điều trị :"},
            {"tinh_trang_ra_vien","Tình trạng người bệnh khi ra viện :"},
            {"huong_dieu_tri","Hướng điều trị và các chế độ tiếp theo "}
        };
        for (String[] pair : anchors) ANCHORS.put(pair[0], pair[1]);
    }

    public XWPFDocument open(MultipartFile template) throws Exception {
        if (template == null || template.isEmpty())
            throw new IllegalArgumentException("Vui lòng chọn mẫu Word .docx từ máy của bạn");
        if (template.getOriginalFilename() == null || !template.getOriginalFilename().toLowerCase().endsWith(".docx"))
            throw new IllegalArgumentException("Mẫu phải là file .docx");
        return open(template.getBytes());
    }

    public XWPFDocument open(byte[] bytes) throws Exception {
        InputStream stream = new ByteArrayInputStream(bytes);
        try (stream) { return new XWPFDocument(stream); }
    }

    public List<Field> fields(XWPFDocument document) {
        Set<String> names = new LinkedHashSet<>();
        for (XWPFParagraph paragraph : paragraphs(document)) {
            Matcher matcher = TOKEN.matcher(paragraph.getText());
            while (matcher.find()) names.add(matcher.group(1));
        }
        if (names.isEmpty()) {
            List<String> lines = paragraphs(document).stream().map(XWPFParagraph::getText).toList();
            ANCHORS.forEach((name, anchor) -> {
                if (lines.stream().anyMatch(line -> Pattern.compile(Pattern.quote(anchor) + "\\.{3,}").matcher(line).find()))
                    names.add(name);
            });
            if (lines.stream().anyMatch(line -> line.contains("Sinh ngày:"))) names.add("ngay_sinh");
            if (lines.stream().anyMatch(line -> line.contains("Tuổi:"))) names.add("tuoi");
            if (lines.stream().anyMatch(line -> line.contains("Nam ☐") || line.contains("Nữ ☐"))) names.add("gioi_tinh");
            if (lines.stream().anyMatch(line -> line.contains("Huyết áp"))) names.add("huyet_ap");
            if (lines.stream().anyMatch(line -> line.contains("Điều trị ngoại trú từ ngày"))) {
                names.add("dieu_tri_tu_ngay");
                names.add("dieu_tri_den_ngay");
            }
        }
        return names.stream().map(name -> new Field(name, LABELS.getOrDefault(name, name))).toList();
    }

    public boolean hasPlaceholders(XWPFDocument document) {
        return paragraphs(document).stream().anyMatch(p -> TOKEN.matcher(p.getText()).find());
    }

    public byte[] generate(XWPFDocument document, Map<String, String> input) throws Exception {
        Map<String, String> values = new LinkedHashMap<>();
        input.forEach((k, v) -> values.put(PatientParser.key(k), v == null ? "" : v.trim()));
        boolean placeholders = hasPlaceholders(document);
        for (XWPFParagraph paragraph : paragraphs(document)) {
            String before = paragraph.getText();
            String after = placeholders ? replaceTokens(before, values) : fillOriginal(before, values);
            if (!before.equals(after)) replaceParagraph(paragraph, after);
        }
        try (ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            document.write(out);
            return out.toByteArray();
        }
    }

    private String replaceTokens(String before, Map<String, String> values) {
        Matcher matcher = TOKEN.matcher(before);
        StringBuilder result = new StringBuilder();
        while (matcher.find()) matcher.appendReplacement(result, Matcher.quoteReplacement(values.getOrDefault(matcher.group(1), "")));
        matcher.appendTail(result);
        return result.toString();
    }

    private String fillOriginal(String before, Map<String, String> values) {
        String text = before;
        for (var entry : ANCHORS.entrySet()) {
            String value = values.get(entry.getKey());
            if (value == null || value.isBlank()) continue;
            String anchor = entry.getValue();
            text = text.replaceFirst(Pattern.quote(anchor) + "\\.{3,}", Matcher.quoteReplacement(anchor + value));
        }
        text = fillPattern(text, "(Sinh ngày:)\\s*(?:☐\\s*){8}", values.get("ngay_sinh"));
        text = fillPattern(text, "(Tuổi:)\\s*(?:☐\\s*){2}", values.get("tuoi"));
        text = fillPattern(text, "(Huyết áp)\\.{3,}/\\.{3,}", values.get("huyet_ap"));
        text = fillPattern(text, "(Điều trị ngoại trú từ ngày)\\.{3,}/\\.{3,}/\\.{3,}", values.get("dieu_tri_tu_ngay"));
        text = fillPattern(text, "(đến ngày)\\.{3,}/\\.{3,}/\\.{3,}", values.get("dieu_tri_den_ngay"));
        String gender = PatientParser.key(values.getOrDefault("gioi_tinh", ""));
        if (gender.equals("nam")) text = text.replace("Nam ☐", "Nam ☒");
        if (gender.equals("nu")) text = text.replace("Nữ ☐", "Nữ ☒");
        return text;
    }

    private String fillPattern(String text, String regex, String value) {
        if (value == null || value.isBlank()) return text;
        Matcher matcher = Pattern.compile(regex).matcher(text);
        return matcher.replaceFirst(Matcher.quoteReplacement(matcher.find(0) ? matcher.group(1) + value : value));
    }

    private void replaceParagraph(XWPFParagraph paragraph, String text) {
        List<XWPFRun> runs = paragraph.getRuns();
        if (runs.isEmpty()) paragraph.createRun().setText(text);
        else {
            runs.get(0).setText(text, 0);
            for (int i = 1; i < runs.size(); i++) runs.get(i).setText("", 0);
        }
    }

    private List<XWPFParagraph> paragraphs(XWPFDocument document) {
        List<XWPFParagraph> result = new ArrayList<>(document.getParagraphs());
        for (XWPFTable table : document.getTables())
            for (XWPFTableRow row : table.getRows())
                for (XWPFTableCell cell : row.getTableCells()) result.addAll(cell.getParagraphs());
        document.getHeaderList().forEach(header -> result.addAll(header.getParagraphs()));
        document.getFooterList().forEach(footer -> result.addAll(footer.getParagraphs()));
        return result;
    }
}
