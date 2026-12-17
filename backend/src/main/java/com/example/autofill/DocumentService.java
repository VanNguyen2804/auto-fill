package com.example.autofill;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.time.Year;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Comparator;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

@Service
public class DocumentService {
    public byte[] generateCombined(byte[] medical, byte[] treatment, Map<String, String> values) throws Exception {
        byte[] first;
        byte[] second;
        try (var document = open(medical)) { first = generate(document, values); }
        try (var document = open(treatment)) {
            prepareTreatmentDiagnosis(document);
            second = generate(document, values);
        }
        try (var target = open(first); var source = open(second); var out = new ByteArrayOutputStream()) {
            trimMedicalTail(target);
            reserveSignatureSpace(target);
            removeTreatmentTailLabels(source);
            for (var paragraph : paragraphs(source)) {
                if (anchorPattern("Họ và tên người bệnh:").matcher(paragraph.getText()).find())
                    paragraph.setAlignment(org.apache.poi.xwpf.usermodel.ParagraphAlignment.LEFT);
            }
            normalizeCombinedPage(source);
            var copied = new java.util.HashMap<String, org.apache.poi.openxml4j.opc.PackagePart>();
            var relationships = new java.util.HashMap<String, String>();
            for (var rel : source.getPackagePart().getRelationships()) {
                String relationshipKind = rel.getRelationshipType().substring(rel.getRelationshipType().lastIndexOf('/') + 1);
                if (Set.of("styles", "stylesWithEffects", "numbering", "settings", "webSettings", "fontTable", "theme").contains(relationshipKind)) continue;
                org.apache.poi.openxml4j.opc.PackageRelationship added;
                if (rel.getTargetMode() == org.apache.poi.openxml4j.opc.TargetMode.EXTERNAL)
                    added = target.getPackagePart().addExternalRelationship(rel.getTargetURI().toString(), rel.getRelationshipType());
                else {
                    var part = copyPart(source.getPackagePart().getRelatedPart(rel), target.getPackage(), copied);
                    added = target.getPackagePart().addRelationship(part.getPartName(), org.apache.poi.openxml4j.opc.TargetMode.INTERNAL, rel.getRelationshipType());
                }
                relationships.put(rel.getId(), added.getId());
            }
            var body = (org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody) source.getDocument().getBody().copy();
            remapRelationships(body.getDomNode(), relationships);
            if (source.getStyles() != null) {
                var styles = org.openxmlformats.schemas.wordprocessingml.x2006.main.StylesDocument.Factory
                    .parse(source.getStyles().getPackagePart().getInputStream()).getStyles();
                if (target.getStyles() == null) target.createStyles();
                var ids = new java.util.HashMap<String, String>();
                for (var style : styles.getStyleList()) ids.put(style.getStyleId(), "treatment_" + style.getStyleId());
                remapStyles(body.getDomNode(), ids);
                for (var style : styles.getStyleList()) {
                    var copy = (org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle) style.copy();
                    copy.setStyleId(ids.get(style.getStyleId()));
                    remapStyles(copy.getDomNode(), ids);
                    target.getStyles().addStyle(new org.apache.poi.xwpf.usermodel.XWPFStyle(copy));
                }
            }
            var targetBody = target.getDocument().getBody();
            var boundary = target.createParagraph();
            var section = boundary.getCTP().addNewPPr().addNewSectPr();
            if (targetBody.isSetSectPr()) section.set(targetBody.getSectPr());
            var parent = targetBody.getDomNode();
            var finalSection = targetBody.isSetSectPr() ? targetBody.getSectPr().getDomNode() : null;
            for (var node = body.getDomNode().getFirstChild(); node != null; node = node.getNextSibling()) {
                if ("sectPr".equals(node.getLocalName())) continue;
                parent.insertBefore(parent.getOwnerDocument().importNode(node, true), finalSection);
            }
            if (body.isSetSectPr()) targetBody.setSectPr(body.getSectPr());
            var treatmentSection = targetBody.isSetSectPr() ? targetBody.getSectPr() : targetBody.addNewSectPr();
            (treatmentSection.isSetType() ? treatmentSection.getType() : treatmentSection.addNewType())
                .setVal(org.openxmlformats.schemas.wordprocessingml.x2006.main.STSectionMark.NEXT_PAGE);
            target.write(out);
            return out.toByteArray();
        }
    }

    private void prepareTreatmentDiagnosis(XWPFDocument document) {
        for (var paragraph : paragraphs(document)) {
            String text = paragraph.getText();
            Matcher label = Pattern.compile("(?iu)^(\\s*Chẩn\\s+đoán\\s*[:：]?)([\\s.…]*)$").matcher(text);
            if (label.matches())
                replaceParagraph(paragraph, label.group(1).stripTrailing() + " {{chan_doan_ban_dau}}" + label.group(2));
        }
    }

    private void removeTreatmentTailLabels(XWPFDocument document) {
        int lastTable = -1;
        for (int i = 0; i < document.getBodyElements().size(); i++)
            if (document.getBodyElements().get(i) instanceof XWPFTable) lastTable = i;
        if (lastTable < 0) return;
        for (int i = document.getBodyElements().size() - 1; i > lastTable; i--) {
            if (document.getBodyElements().get(i) instanceof XWPFParagraph p) {
                String text = p.getText().strip();
                if (text.equalsIgnoreCase("PHIẾU ĐIỀU TRỊ") || text.matches("(?iu)Tờ\\s+số\\s*[:：]\\s*[.\\s…]*"))
                    document.removeBodyElement(i);
            }
        }
    }

    private boolean hasDrawing(XWPFParagraph paragraph) {
        var node = (org.w3c.dom.Element) paragraph.getCTP().getDomNode();
        String ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        return node.getElementsByTagNameNS(ns, "drawing").getLength() > 0
            || node.getElementsByTagNameNS(ns, "pict").getLength() > 0;
    }

    private void trimMedicalTail(XWPFDocument document) {
        var body = document.getDocument().getBody();
        while (!document.getBodyElements().isEmpty()) {
            int last = document.getBodyElements().size() - 1;
            var element = document.getBodyElements().get(last);
            if (!(element instanceof XWPFParagraph p) || !p.getText().isBlank()
                || hasDrawing(p)) break;
            if (p.getCTP().isSetPPr() && p.getCTP().getPPr().isSetSectPr())
                body.setSectPr(p.getCTP().getPPr().getSectPr());
            document.removeBodyElement(last);
        }
    }

    private void reserveSignatureSpace(XWPFDocument document) {
        var signature = document.getParagraphs().stream()
            .filter(p -> p.getText().contains("Giám đốc bệnh viện") && p.getText().contains("Bác sỹ khám bệnh"))
            .findFirst();
        if (signature.isEmpty()) return;
        for (var paragraph : document.getParagraphs()) {
            if (paragraph.getText().matches("[\\s.…]{10,}") && !hasDrawing(paragraph)) {
                paragraph.setSpacingBetween(9, org.apache.poi.xwpf.usermodel.LineSpacingRule.EXACT);
                paragraph.setSpacingBefore(0);
                paragraph.setSpacingAfter(0);
            }
        }
        signature.get().setSpacingAfter(840);
    }

    private void normalizeCombinedPage(XWPFDocument document) {
        String ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var body = document.getDocument().getBody();
        var breaks = ((org.w3c.dom.Element) body.getDomNode()).getElementsByTagNameNS(ns, "br");
        for (int i = breaks.getLength() - 1; i >= 0; i--) {
            var element = (org.w3c.dom.Element) breaks.item(i);
            if (Set.of("column", "page").contains(element.getAttributeNS(ns, "type")))
                element.getParentNode().removeChild(element);
        }
        var sections = ((org.w3c.dom.Element) body.getDomNode()).getElementsByTagNameNS(ns, "sectPr");
        for (int i = sections.getLength() - 1; i >= 0; i--) {
            var node = sections.item(i);
            if (node.getParentNode() != body.getDomNode()) node.getParentNode().removeChild(node);
        }
        while (!document.getBodyElements().isEmpty()) {
            int last = document.getBodyElements().size() - 1;
            var element = document.getBodyElements().get(last);
            if (!(element instanceof XWPFParagraph p) || !p.getText().isBlank()
                || hasDrawing(p)) break;
            document.removeBodyElement(last);
        }
        for (var p : paragraphs(document)) {
            p.setSpacingBefore(0);
            p.setSpacingAfter(0);
            p.setPageBreak(false);
        }
        for (var table : document.getTables()) for (var row : table.getRows()) {
            if (row.getHeight() > 10000) row.setHeight(10000);
            for (var cell : row.getTableCells()) {
                while (cell.getParagraphs().size() > 1) {
                    int last = cell.getParagraphs().size() - 1;
                    var p = cell.getParagraphs().get(last);
                    if (!p.getText().isBlank() || hasDrawing(p)) break;
                    cell.removeParagraph(last);
                }
            }
        }
        var section = body.isSetSectPr() ? body.getSectPr() : body.addNewSectPr();
        if (section.isSetCols()) section.unsetCols();
        if (section.isSetType()) section.unsetType();
        var size = section.isSetPgSz() ? section.getPgSz() : section.addNewPgSz();
        size.setW(java.math.BigInteger.valueOf(11906));
        size.setH(java.math.BigInteger.valueOf(16838));
        var margins = section.isSetPgMar() ? section.getPgMar() : section.addNewPgMar();
        margins.setTop(java.math.BigInteger.valueOf(780));
        margins.setBottom(java.math.BigInteger.valueOf(280));
        margins.setLeft(java.math.BigInteger.valueOf(850));
        margins.setRight(java.math.BigInteger.valueOf(280));
    }

    private void remapStyles(org.w3c.dom.Node node, Map<String, String> ids) {
        if (node instanceof org.w3c.dom.Element element && Set.of("pStyle", "rStyle", "tblStyle", "basedOn", "next", "link").contains(element.getLocalName())) {
            String ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            String value = element.getAttributeNS(ns, "val");
            if (ids.containsKey(value)) element.setAttributeNS(ns, "w:val", ids.get(value));
        }
        for (var child = node.getFirstChild(); child != null; child = child.getNextSibling()) remapStyles(child, ids);
    }

    private void remapRelationships(org.w3c.dom.Node node, Map<String, String> ids) {
        if (node.hasAttributes()) for (int i = 0; i < node.getAttributes().getLength(); i++) {
            var attr = node.getAttributes().item(i);
            if ("http://schemas.openxmlformats.org/officeDocument/2006/relationships".equals(attr.getNamespaceURI()) && ids.containsKey(attr.getNodeValue()))
                attr.setNodeValue(ids.get(attr.getNodeValue()));
        }
        for (var child = node.getFirstChild(); child != null; child = child.getNextSibling()) remapRelationships(child, ids);
    }

    private org.apache.poi.openxml4j.opc.PackagePart copyPart(org.apache.poi.openxml4j.opc.PackagePart source,
            org.apache.poi.openxml4j.opc.OPCPackage target, Map<String, org.apache.poi.openxml4j.opc.PackagePart> copied) throws Exception {
        String name = source.getPartName().getName();
        if (copied.containsKey(name)) return copied.get(name);
        var partName = org.apache.poi.openxml4j.opc.PackagingURIHelper.createPartName("/treatment" + name);
        var part = target.createPart(partName, source.getContentType());
        copied.put(name, part);
        try (var in = source.getInputStream(); var out = part.getOutputStream()) { in.transferTo(out); }
        for (var rel : source.getRelationships()) {
            if (rel.getTargetMode() == org.apache.poi.openxml4j.opc.TargetMode.EXTERNAL)
                part.addExternalRelationship(rel.getTargetURI().toString(), rel.getRelationshipType(), rel.getId());
            else part.addRelationship(copyPart(source.getRelatedPart(rel), target, copied).getPartName(),
                org.apache.poi.openxml4j.opc.TargetMode.INTERNAL, rel.getRelationshipType(), rel.getId());
        }
        return part;
    }
    public record Field(String name, String label, String section) {
        public Field(String name, String label) { this(name, label, ""); }
    }
    private static final Pattern TOKEN = Pattern.compile("\\{\\{\\s*([a-zA-Z][a-zA-Z0-9_]*)\\s*}}", Pattern.UNICODE_CASE);
    private static final Pattern SECTION = Pattern.compile("^\\s*([IVXLCDM]+)\\s*[.．:)）-]?\\s+([^:：.]+?)\\s*(?:[:：].*)?$", Pattern.CASE_INSENSITIVE);
    private static final String SUMMARY_SECTION = "TỔNG KẾT BỆNH ÁN";
    private static final Pattern HEALTH_CARD = Pattern.compile("(?i)(Số thẻ BHYT)\\s*((?:☐\\s*){15})");
    private static final Pattern BIRTH_YEAR = Pattern.compile("(?<!\\d)(?:19|20)\\d{2}(?!\\d)");
    private static final Map<String, String> ANCHORS = new LinkedHashMap<>();
    static {
        String[][] anchors = {
            {"ma_benh_nhan","MÃ BN:"},{"ngay_sinh","Sinh ngày:"},{"gioi_tinh","Giới:"},
            {"tuoi","Tuổi"},{"thoi_gian_kham","Đến khám bệnh lúc:"},
            {"so_the_bhyt","Số thẻ BHYT"},
            {"benh_vien","Bệnh viện:"},{"khoa","KHOA:"},{"so_ngoai_tru","Số ngoại trú:"},
            {"so_luu_tru","Số lưu trữ:"},{"ho_ten","Họ và tên (In hoa) :"},
            {"nghe_nghiep","Nghề nghiệp:"},{"dan_toc","Dân tộc:"},{"quoc_tich","Ngoại kiều:"},
            {"so_nha","Số nhà "},{"duong","Đường:"},{"thon_pho","Thôn, phố"},{"xa_phuong","Xã, phường:"},
            {"quan_huyen","Huyện (Q,Tx)"},{"tinh_thanh","Tỉnh, thành phố"},
            {"noi_lam_viec","Nơi làm việc:"},{"nguoi_nha","Họ tên, địa chỉ người nhà khi cần báo tin:"},
            {"dien_thoai","Điện thoại số :"},{"chan_doan_gioi_thieu","Chẩn đoán của nơi giới thiệu"},
            {"ly_do_vao_vien","LÝ DO VÀO VIỆN :"},{"qua_trinh_benh_ly","Quá trình bệnh lý:"},
            {"benh_su","Bệnh sử:"},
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
        Map<String, Field> labels = new LinkedHashMap<>();
        String section = "";
        for (XWPFParagraph paragraph : bodyParagraphs(document)) {
            String line = paragraph.getText();
            Matcher heading = SECTION.matcher(line);
            if (heading.matches()) {
                section = heading.group(1).toUpperCase() + ". " + heading.group(2).trim();
            } else if (line.trim().equalsIgnoreCase(SUMMARY_SECTION)) {
                section = line.trim();
            }
            Matcher matcher = TOKEN.matcher(line);
            while (matcher.find()) labels.putIfAbsent(matcher.group(1),
                new Field(matcher.group(1), labelBeforeToken(line, matcher.start(), matcher.group(1)), section));
            Matcher dotted = Pattern.compile("([^:;\\n.]{2,}?)\\s*[:：]\\s*\\.{3,}").matcher(line);
            while (dotted.find()) {
                String label = cleanLabel(dotted.group(1).replaceFirst("^\\s*[IVXLCDM]+\\s*[.．:)）-]?\\s+", ""));
                String name = fieldName(label);
                if (!name.isBlank()) labels.putIfAbsent(name, new Field(name, label, section));
            }
            for (var entry : ANCHORS.entrySet().stream()
                .sorted(Comparator.comparingInt(item -> anchorStart(line, item.getValue()))).toList()) {
                Matcher anchorMatch = anchorPattern(entry.getValue()).matcher(line);
                if (anchorMatch.find() && (!entry.getValue().trim().endsWith(":")
                    || line.substring(anchorMatch.start(), anchorMatch.end()).contains(":")
                    || line.substring(anchorMatch.end()).matches("^\\s*\\.{3,}.*")))
                    labels.putIfAbsent(entry.getKey(), new Field(entry.getKey(), cleanLabel(entry.getValue()), section));
            }
            if (anchorPattern("SỐ HSBA:").matcher(line).find())
                labels.putIfAbsent("so_luu_tru", new Field("so_luu_tru", "SỐ HSBA", section));
            Matcher healthCard = HEALTH_CARD.matcher(line);
            if (healthCard.find()) labels.putIfAbsent("so_the_bhyt",
                new Field("so_the_bhyt", healthCard.group(1), section));
        }
        Matcher extraTokens = TOKEN.matcher(document.getDocument().xmlText());
        while (extraTokens.find()) {
            String name = extraTokens.group(1);
            labels.putIfAbsent(name, new Field(name, cleanLabel(ANCHORS.getOrDefault(name,
                name.equals("dien_tien_benh") ? "Diễn tiến bệnh" : name))));
        }
        return List.copyOf(labels.values());
    }

    private List<XWPFParagraph> bodyParagraphs(XWPFDocument document) {
        List<XWPFParagraph> result = new ArrayList<>();
        for (IBodyElement element : document.getBodyElements()) {
            if (element instanceof XWPFParagraph paragraph) result.add(paragraph);
            else if (element instanceof XWPFTable table)
                for (XWPFTableRow row : table.getRows())
                    for (XWPFTableCell cell : row.getTableCells()) result.addAll(cell.getParagraphs());
        }
        document.getHeaderList().forEach(header -> result.addAll(header.getParagraphs()));
        document.getFooterList().forEach(footer -> result.addAll(footer.getParagraphs()));
        return result;
    }

    private String labelBeforeToken(String line, int tokenStart, String name) {
        String before = line.substring(0, tokenStart);
        int boundary = Math.max(before.lastIndexOf(';'), Math.max(before.lastIndexOf('\n'), before.lastIndexOf('\t')));
        String label = cleanLabel(before.substring(boundary + 1));
        return label.isBlank() ? name : label;
    }

    private String cleanLabel(String label) {
        return label.replaceAll("^[+\\s]+", "").trim().replaceFirst("[\\s:：]+$", "").trim();
    }

    private Pattern anchorPattern(String anchor) {
        String trimmed = anchor.trim();
        boolean colon = trimmed.endsWith(":");
        if (colon) trimmed = trimmed.substring(0, trimmed.length() - 1);
        StringBuilder flexible = new StringBuilder();
        for (int i = 0; i < trimmed.length(); i++) {
            char character = trimmed.charAt(i);
            if (Character.isWhitespace(character)) flexible.append("\\s*");
            else if (character == ',' || character == '(' || character == ')')
                flexible.append("\\s*").append(Pattern.quote(String.valueOf(character))).append("\\s*");
            else flexible.append(Pattern.quote(String.valueOf(character)));
        }
        if (colon) flexible.append("\\s*[:：]?");
        return Pattern.compile(flexible.toString(), Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE);
    }

    private int anchorStart(String line, String anchor) {
        Matcher match = anchorPattern(anchor).matcher(line);
        return match.find() ? match.start() : Integer.MAX_VALUE;
    }

    private String fieldName(String label) {
        String compact = PatientParser.key(label).replace("_", "");
        for (var entry : ANCHORS.entrySet()) {
            if (PatientParser.key(entry.getValue()).replace("_", "").equals(compact)) return entry.getKey();
        }
        return PatientParser.key(label);
    }

    public boolean hasPlaceholders(XWPFDocument document) {
        return TOKEN.matcher(document.getDocument().xmlText()).find()
            || paragraphs(document).stream().anyMatch(p -> TOKEN.matcher(p.getText()).find());
    }

    public byte[] generate(XWPFDocument document, Map<String, String> input) throws Exception {
        Map<String, String> values = new LinkedHashMap<>();
        input.forEach((k, v) -> values.put(PatientParser.key(k), v == null ? "" : v.trim()));
        String diagnosis = values.getOrDefault("chan_doan_ban_dau", values.getOrDefault("chan_doan", ""));
        if (diagnosis.isBlank()) diagnosis = values.getOrDefault("chan_doan", "");
        if (!diagnosis.isBlank()) values.put("chan_doan_ban_dau", diagnosis);
        if (!diagnosis.isBlank())
            values.put("tien_su_ban_than", diagnosis);
        values.put("ly_do_vao_vien", "Tái khám");
        values.put("qua_trinh_benh_ly", diagnosis.isBlank() ? "Tái khám" : diagnosis + " tái khám");
        values.put("kham_toan_than", "Bệnh tỉnh, da niêm hồng.");
        values.put("kham_cac_bo_phan", "Tim đều, phổi ran thô, bụng mềm");
        values.computeIfPresent("ho_ten", (key, value) -> value.toUpperCase(java.util.Locale.forLanguageTag("vi-VN")));
        values.computeIfPresent("thoi_gian_kham", (key, value) -> time24(value));
        Matcher year = BIRTH_YEAR.matcher(values.getOrDefault("ngay_sinh", ""));
        String birthYear = null;
        while (year.find()) birthYear = year.group();
        if (birthYear != null) {
            int age = Year.now(ZoneId.of("Asia/Ho_Chi_Minh")).getValue() - Integer.parseInt(birthYear);
            if (age >= 0 && age <= 125) values.put("tuoi", Integer.toString(age));
        }
        fillTextBoxes(document, values);
        fillAgePicture(document, values.get("tuoi"));
        Set<String> tokenFields = new LinkedHashSet<>();
        for (var paragraph : paragraphs(document)) {
            Matcher tokens = TOKEN.matcher(paragraph.getText());
            while (tokens.find()) tokenFields.add(tokens.group(1));
        }
        boolean boxedBirth = document.getDocument().xmlText().contains("txbxContent");
        for (XWPFParagraph paragraph : paragraphs(document)) {
            markGenderPictures(document, paragraph, values.getOrDefault("gioi_tinh", ""));
            String before = paragraph.getText();
            String after = replaceTokens(fillOriginal(before, values, tokenFields), values);
            if (!before.equals(after)) replaceParagraph(paragraph, after);
            insertAfterLabel(paragraph, before, "MÃ BN:", "ma_benh_nhan", values.get("ma_benh_nhan"));
            insertAfterLabel(paragraph, before, "SỐ HSBA:", "so_luu_tru", values.get("so_luu_tru"));
            insertAfterLabel(paragraph, before, "Họ và tên (In hoa):", "ho_ten", values.get("ho_ten"));
            String birthDate = values.get("ngay_sinh");
            if (!boxedBirth)
                insertAfterLabel(paragraph, before, "Sinh ngày:", "ngay_sinh",
                birthDate != null && birthDate.matches("\\d{4}") ? "    " + birthDate : birthDate);
            if (!boxedBirth) insertAfterLabel(paragraph, before, "Tuổi", "tuoi", values.get("tuoi"));
            if (!boxedBirth) insertAfterLabel(paragraph, before, "Số thẻ BHYT", "so_the_bhyt", values.get("so_the_bhyt"));
        }
        removeRepeatedHistoryDefault(document);
        for (var paragraph : paragraphs(document)) styleValues(paragraph, values, boxedBirth);
        try (ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            document.write(out);
            return out.toByteArray();
        }
    }

    private org.w3c.dom.Element inputProperties(org.w3c.dom.Document document, String ns) {
        var properties = document.createElementNS(ns, "w:rPr");
        var fonts = document.createElementNS(ns, "w:rFonts");
        for (String name : List.of("ascii", "hAnsi", "eastAsia", "cs")) fonts.setAttributeNS(ns, "w:" + name, "Times New Roman");
        properties.appendChild(fonts);
        for (String name : List.of("b", "bCs", "i", "iCs", "sz", "szCs")) {
            var property = document.createElementNS(ns, "w:" + name);
            property.setAttributeNS(ns, "w:val", name.startsWith("sz") ? "22" : "0");
            properties.appendChild(property);
        }
        return properties;
    }

    private void styleValues(XWPFParagraph paragraph, Map<String, String> values, boolean boxed) {
        String text = paragraph.getText();
        boolean[] styled = new boolean[text.length()];
        for (var entry : values.entrySet()) {
            if (entry.getValue().isBlank() || entry.getKey().equals("gioi_tinh")
                || boxed && Set.of("ngay_sinh", "tuoi", "so_the_bhyt").contains(entry.getKey())) continue;
            int start = text.indexOf(entry.getValue());
            while (start >= 0) {
                Arrays.fill(styled, start, start + entry.getValue().length(), true);
                start = text.indexOf(entry.getValue(), start + entry.getValue().length());
            }
        }
        String ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        int offset = 0;
        for (var run : paragraph.getRuns()) {
            var original = run.getCTR().getDomNode();
            var document = original.getOwnerDocument();
            List<org.w3c.dom.Node> children = new ArrayList<>();
            for (var child = original.getFirstChild(); child != null; child = child.getNextSibling()) children.add(child);
            for (var child : children) {
                if (child.getNodeType() != org.w3c.dom.Node.ELEMENT_NODE) continue;
                if (child.getLocalName().equals("rPr")) continue;
                if (child.getLocalName().equals("t")) {
                    StringBuilder contents = new StringBuilder();
                    for (var part = child.getFirstChild(); part != null; part = part.getNextSibling()) contents.append(part.getNodeValue());
                    String content = contents.toString();
                    for (int start = 0; start < content.length();) {
                        boolean selected = offset + start < styled.length && styled[offset + start];
                        int end = start + 1;
                        while (end < content.length() && (offset + end < styled.length && styled[offset + end]) == selected) end++;
                        var replacement = document.createElementNS(ns, "w:r");
                        if (selected) replacement.appendChild(inputProperties(document, ns));
                        else if (run.getCTR().isSetRPr()) replacement.appendChild(run.getCTR().getRPr().getDomNode().cloneNode(true));
                        var node = document.createElementNS(ns, "w:t");
                        node.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
                        node.appendChild(document.createTextNode(content.substring(start, end)));
                        replacement.appendChild(node);
                        original.getParentNode().insertBefore(replacement, original);
                        start = end;
                    }
                    offset += content.length();
                } else {
                    var replacement = document.createElementNS(ns, "w:r");
                    if (run.getCTR().isSetRPr()) replacement.appendChild(run.getCTR().getRPr().getDomNode().cloneNode(true));
                    replacement.appendChild(child.cloneNode(true));
                    original.getParentNode().insertBefore(replacement, original);
                    if (Set.of("tab", "br", "cr").contains(child.getLocalName())) offset++;
                }
            }
            original.getParentNode().removeChild(original);
        }
    }

    private void removeRepeatedHistoryDefault(XWPFDocument document) {
        boolean inHistory = false;
        boolean seen = false;
        Pattern revisit = Pattern.compile("tái\\s+khám", Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE);
        for (var paragraph : paragraphs(document)) {
            String text = paragraph.getText();
            if (anchorPattern(ANCHORS.get("qua_trinh_benh_ly")).matcher(text).find()) {
                inHistory = true;
                seen = false;
            } else if (inHistory && text.stripLeading().matches("(?:\\d+[.)]|[IVXLCDM]+\\.).*")) {
                inHistory = false;
            }
            if (!inHistory) continue;
            if (!revisit.matcher(text).find()) continue;
            // A continuation containing only dotted writing space and the default
            // may already be present in the uploaded template.
            String withoutRevisit = revisit.matcher(text).replaceAll("");
            if (seen && withoutRevisit.matches("[\\s.\\u2026]*")) {
                replaceParagraph(paragraph, withoutRevisit);
            } else {
                seen = true;
            }
        }
    }
    private String time24(String value) {
        Matcher matcher = Pattern.compile("(?i)(?<!\\d)(1[0-2]|0?[1-9]):([0-5]\\d)(?::([0-5]\\d))?\\s*([AP])\\.?M\\.?").matcher(value);
        StringBuilder result = new StringBuilder();
        while (matcher.find()) {
            int hour = Integer.parseInt(matcher.group(1)) % 12 + (matcher.group(4).equalsIgnoreCase("P") ? 12 : 0);
            matcher.appendReplacement(result, String.format(java.util.Locale.ROOT, "%02d:%s%s", hour, matcher.group(2),
                matcher.group(3) == null ? "" : ":" + matcher.group(3)));
        }
        matcher.appendTail(result);
        return result.toString();
    }

    private void markGenderPictures(XWPFDocument document, XWPFParagraph paragraph, String value) throws Exception {
        String gender = PatientParser.key(value);
        if (!gender.equals("nam") && !gender.equals("nu")) return;
        String line = PatientParser.key(paragraph.getText());
        if (!line.contains("gioi") || !line.contains("nam") || !line.contains("nu")) return;
        List<org.apache.poi.xwpf.usermodel.XWPFPicture> pictures = new ArrayList<>();
        for (XWPFRun run : paragraph.getRuns()) pictures.addAll(run.getEmbeddedPictures());
        if (pictures.size() != 2) return;
        var picture = pictures.get(gender.equals("nam") ? 0 : 1);
        var source = picture.getPictureData();
        if (source == null) return;
        var original = javax.imageio.ImageIO.read(new ByteArrayInputStream(source.getData()));
        if (original == null) return;
        int width = Math.max(80, original.getWidth());
        int height = Math.max(80, original.getHeight());
        var marked = new java.awt.image.BufferedImage(width, height, java.awt.image.BufferedImage.TYPE_INT_ARGB);
        var graphics = marked.createGraphics();
        graphics.drawImage(original, 0, 0, width, height, null);
        graphics.setRenderingHint(java.awt.RenderingHints.KEY_ANTIALIASING, java.awt.RenderingHints.VALUE_ANTIALIAS_ON);
        graphics.setColor(java.awt.Color.BLACK);
        graphics.setStroke(new java.awt.BasicStroke(Math.max(3f, width / 18f)));
        graphics.drawLine(width / 4, height / 4, width * 3 / 4, height * 3 / 4);
        graphics.drawLine(width * 3 / 4, height / 4, width / 4, height * 3 / 4);
        graphics.dispose();
        try (ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            javax.imageio.ImageIO.write(marked, "png", output);
            String relation = document.addPictureData(output.toByteArray(), XWPFDocument.PICTURE_TYPE_PNG);
            picture.getCTPicture().getBlipFill().getBlip().setEmbed(relation);
        }
    }

    private void fillAgePicture(XWPFDocument document, String age) throws Exception {
        if (age == null || !age.matches("\\d{1,2}")) return;
        for (XWPFParagraph paragraph : paragraphs(document)) {
            if (!paragraph.getText().contains("Tuổi")) continue;
            for (XWPFRun run : paragraph.getRuns()) for (var picture : run.getEmbeddedPictures()) {
                var source = picture.getPictureData();
                if (source == null) continue;
                var original = javax.imageio.ImageIO.read(new ByteArrayInputStream(source.getData()));
                if (original == null) continue;
                int width = Math.max(160, original.getWidth()), height = Math.max(140, original.getHeight());
                var image = new java.awt.image.BufferedImage(width, height, java.awt.image.BufferedImage.TYPE_INT_ARGB);
                var g = image.createGraphics();
                g.drawImage(original, 0, 0, width, height, null);
                g.setRenderingHint(java.awt.RenderingHints.KEY_TEXT_ANTIALIASING, java.awt.RenderingHints.VALUE_TEXT_ANTIALIAS_ON);
                g.setColor(java.awt.Color.BLACK);
                String family = "Times New Roman";
                double points = 11;
                int style = java.awt.Font.PLAIN;
                double pictureHeightPoints = picture.getCTPicture().getSpPr().getXfrm().getExt().getCy() / 12700.0;
                g.setFont(new java.awt.Font(family, style, Math.max(1, (int) Math.round(points * height / pictureHeightPoints))));
                String digits = String.format(java.util.Locale.ROOT, "%02d", Integer.parseInt(age));
                for (int i = 0; i < 2; i++) {
                    String digit = digits.substring(i, i + 1);
                    g.drawString(digit, i * width / 2 + (width / 2 - g.getFontMetrics().stringWidth(digit)) / 2,
                        (height / 2 - g.getFontMetrics().getHeight()) / 2 + g.getFontMetrics().getAscent());
                }
                g.dispose();
                try (var output = new ByteArrayOutputStream()) {
                    javax.imageio.ImageIO.write(image, "png", output);
                    picture.getCTPicture().getBlipFill().getBlip().setEmbed(document.addPictureData(output.toByteArray(), XWPFDocument.PICTURE_TYPE_PNG));
                }
                return;
            }
        }
    }

    static List<String> healthCardParts(String card) {
        String compact = card.replaceAll("\\s+", "").toUpperCase(java.util.Locale.ROOT);
        int prefixLength = compact.matches("^[A-Z]{2}.*") ? 2 : 0;
        List<String> parts = new ArrayList<>();
        parts.add(compact.substring(0, prefixLength));
        String digits = compact.substring(prefixLength);
        for (int i = 0; i < 4; i++) {
            int start = i * digits.length() / 4;
            int end = (i + 1) * digits.length() / 4;
            parts.add(digits.substring(start, end));
        }
        return parts;
    }
    private void fillTextBoxes(XWPFDocument document, Map<String, String> values) {
        org.w3c.dom.NodeList boxes = ((org.w3c.dom.Element) document.getDocument().getBody().getDomNode())
            .getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "txbxContent");
        String ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        for (int b = 0; b < boxes.getLength(); b++) {
            org.w3c.dom.Element box = (org.w3c.dom.Element) boxes.item(b);
            var texts = box.getElementsByTagNameNS(ns, "t");
            for (int t = 0; t < texts.getLength(); t++) {
                var node = texts.item(t);
                StringBuilder contents = new StringBuilder();
                for (var child = node.getFirstChild(); child != null; child = child.getNextSibling())
                    if (child.getNodeValue() != null) contents.append(child.getNodeValue());
                String original = contents.toString();
                if (TOKEN.matcher(original).find()) {
                    while (node.hasChildNodes()) node.removeChild(node.getFirstChild());
                    node.appendChild(node.getOwnerDocument().createTextNode(replaceTokens(original, values)));
                }
            }
            org.w3c.dom.NodeList cells = box.getElementsByTagNameNS(ns, "tc");
            List<org.w3c.dom.Element> slots = new ArrayList<>();
            for (int i = 0; i < cells.getLength(); i++) {
                org.w3c.dom.Element cell = (org.w3c.dom.Element) cells.item(i);
                org.w3c.dom.NodeList widths = cell.getElementsByTagNameNS(ns, "tcW");
                if (widths.getLength() > 0 && Integer.parseInt(((org.w3c.dom.Element) widths.item(0)).getAttributeNS(ns, "w")) < 150) continue;
                slots.add(cell);
            }
            String value = null;
            if (slots.size() == 5 && !values.getOrDefault("so_the_bhyt", "").isBlank()) {
                String card = values.get("so_the_bhyt").replaceAll("\\s+", "").toUpperCase(java.util.Locale.ROOT);
                List<String> parts = healthCardParts(card);
                for (int i = 0; i < slots.size(); i++) {
                    setBoxText(slots.get(i), parts.get(i), ns, formattingRun(document, "Số thẻ BHYT"));
                }
                continue;
            }
            if (slots.size() == 8 || slots.size() == 6) {
                value = birthSlots(values.getOrDefault("ngay_sinh", ""), slots.size());
            } else if (slots.size() == 2) value = values.get("tuoi");
            if (value == null || value.isBlank()) continue;
            for (int i = 0; i < Math.min(slots.size(), value.length()); i++) {
                setBoxText(slots.get(i), String.valueOf(value.charAt(i)), ns,
                    formattingRun(document, slots.size() == 2 ? "Tuổi" : "Sinh ngày:"));
            }
        }
    }

    private XWPFRun formattingRun(XWPFDocument document, String label) {
        for (var paragraph : paragraphs(document)) {
            Matcher match = anchorPattern(label).matcher(paragraph.getText());
            if (!match.find()) continue;
            int position = 0;
            for (var run : paragraph.getRuns()) {
                position += run.text().length();
                if (position >= match.end() && !run.text().isBlank()) return run;
            }
        }
        return null;
    }

    private void setBoxText(org.w3c.dom.Element cell, String value, String ns, XWPFRun reference) {
        var properties = (org.w3c.dom.Element) cell.getElementsByTagNameNS(ns, "tcPr").item(0);
        if (properties != null) {
            var existing = properties.getElementsByTagNameNS(ns, "tcBorders");
            while (existing.getLength() > 0) properties.removeChild(existing.item(0));
            var borders = cell.getOwnerDocument().createElementNS(ns, "w:tcBorders");
            for (String side : List.of("top", "left", "bottom", "right")) {
                var edge = cell.getOwnerDocument().createElementNS(ns, "w:" + side);
                edge.setAttributeNS(ns, "w:val", "single");
                edge.setAttributeNS(ns, "w:sz", "6");
                borders.appendChild(edge);
            }
            properties.appendChild(borders);
        }
        var texts = cell.getElementsByTagNameNS(ns, "t");
        while (texts.getLength() > 0) texts.item(0).getParentNode().removeChild(texts.item(0));
        var paragraph = (org.w3c.dom.Element) cell.getElementsByTagNameNS(ns, "p").item(0);
        var pprList = paragraph.getElementsByTagNameNS(ns, "pPr");
        org.w3c.dom.Element ppr;
        if (pprList.getLength() == 0) {
            ppr = paragraph.getOwnerDocument().createElementNS(ns, "w:pPr");
            paragraph.insertBefore(ppr, paragraph.getFirstChild());
        } else ppr = (org.w3c.dom.Element) pprList.item(0);
        var jcList = ppr.getElementsByTagNameNS(ns, "jc");
        while (jcList.getLength() > 0) ppr.removeChild(jcList.item(0));
        var jc = paragraph.getOwnerDocument().createElementNS(ns, "w:jc");
        jc.setAttributeNS(ns, "w:val", "center");
        ppr.appendChild(jc);
        var run = paragraph.getOwnerDocument().createElementNS(ns, "w:r");
        if (reference != null) {
            var sourceParagraph = reference.getParagraph();
            var styles = ppr.getElementsByTagNameNS(ns, "pStyle");
            while (styles.getLength() > 0) ppr.removeChild(styles.item(0));
            if (sourceParagraph.getStyle() != null) {
                var style = paragraph.getOwnerDocument().createElementNS(ns, "w:pStyle");
                style.setAttributeNS(ns, "w:val", sourceParagraph.getStyle());
                ppr.insertBefore(style, ppr.getFirstChild());
            }
            if (reference.getCTR().isSetRPr()) run.appendChild(reference.getCTR().getRPr().getDomNode().cloneNode(true));
        } else {
            var existingRunProperties = paragraph.getElementsByTagNameNS(ns, "rPr");
            if (existingRunProperties.getLength() > 0) run.appendChild(existingRunProperties.item(0).cloneNode(true));
        }
        var inherited = run.getElementsByTagNameNS(ns, "rPr");
        while (inherited.getLength() > 0) run.removeChild(inherited.item(0));
        run.appendChild(inputProperties(paragraph.getOwnerDocument(), ns));
        var text = paragraph.getOwnerDocument().createElementNS(ns, "w:t");
        text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
        text.appendChild(paragraph.getOwnerDocument().createTextNode(value));
        run.appendChild(text); paragraph.appendChild(run);
    }

    private String birthSlots(String date, int count) {
        String digits = date.replaceAll("[^0-9]", "");
        if (date.matches("\\d{4}")) return " ".repeat(count - 4) + date;
        Matcher parts = Pattern.compile("^(\\d{1,2})[/-](\\d{1,2})(?:[/-](\\d{4}))?$").matcher(date);
        if (parts.matches()) {
            digits = String.format("%02d%02d", Integer.parseInt(parts.group(1)), Integer.parseInt(parts.group(2)));
            if (count >= 8 && parts.group(3) != null) digits += parts.group(3);
        }
        return digits.length() <= count ? digits : "";
    }

    private String replaceTokens(String before, Map<String, String> values) {
        Matcher matcher = TOKEN.matcher(before);
        StringBuilder result = new StringBuilder();
        while (matcher.find()) matcher.appendReplacement(result, Matcher.quoteReplacement(values.getOrDefault(matcher.group(1), "")));
        matcher.appendTail(result);
        return result.toString();
    }

    private String fillOriginal(String before, Map<String, String> values, Set<String> tokenFields) {
        String text = before;
        String visit = values.get("thoi_gian_kham");
        if (visit != null && !visit.isBlank()) {
            text = text.replaceFirst(anchorPattern("Đến khám bệnh lúc:").pattern()
                + "\\s*\\.{3,}\\s*giờ\\s*\\.{3,}\\s*phút\\s*ngày\\s*\\.{3,}\\s*tháng\\s*\\.{3,}\\s*năm\\s*\\.{3,}",
                Matcher.quoteReplacement("Đến khám bệnh lúc: " + visit));
        }
        for (var entry : ANCHORS.entrySet()) {
            if (tokenFields.contains(entry.getKey())) continue;
            String value = values.get(entry.getKey());
            if (value == null || value.isBlank()) continue;
            String anchor = entry.getValue();
            Matcher writingSpace = Pattern.compile("(" + anchorPattern(anchor).pattern() + ")(\\s*)(\\.{3,})").matcher(text);
            if (writingSpace.find()) {
                String suffix = Set.of("ly_do_vao_vien", "tien_su_ban_than", "qua_trinh_benh_ly").contains(entry.getKey())
                    ? " " + writingSpace.group(3) : "";
                text = writingSpace.replaceFirst(Matcher.quoteReplacement(writingSpace.group(1) + " " + value + suffix));
            }
        }
        String birthDate = values.get("ngay_sinh");
        if (birthDate != null && birthDate.matches("\\d{4}"))
            text = fillPattern(text, "(Sinh ngày:)\\s*(?:☐\\s*){8}", "☐ ☐ ☐ ☐ " + birthDate.replaceAll("", " ").trim());
        else text = fillPattern(text, "(Sinh ngày:)\\s*(?:☐\\s*){8}", birthDate);
        text = fillPattern(text, "(Tuổi:)\\s*(?:☐\\s*){2}", values.get("tuoi"));
        text = fillPattern(text, "(Huyết áp)\\.{3,}/\\.{3,}", values.get("huyet_ap"));
        text = fillPattern(text, "(Điều trị ngoại trú từ ngày)\\.{3,}/\\.{3,}/\\.{3,}", values.get("dieu_tri_tu_ngay"));
        text = fillPattern(text, "(đến ngày)\\.{3,}/\\.{3,}/\\.{3,}", values.get("dieu_tri_den_ngay"));
        String gender = PatientParser.key(values.getOrDefault("gioi_tinh", ""));
        if (gender.equals("nam")) text = text.replace("Nam ☐", "Nam ☒");
        if (gender.equals("nu")) text = text.replace("Nữ ☐", "Nữ ☒");
        String card = values.getOrDefault("so_the_bhyt", "");
        if (!card.isBlank()) {
            Matcher boxes = HEALTH_CARD.matcher(text);
            if (boxes.find()) {
                StringBuilder numbered = new StringBuilder(boxes.group(1)).append(' ');
                for (int i = 0; i < card.length(); i++) {
                    if (i > 0) numbered.append(' ');
                    numbered.append(card.charAt(i));
                }
                text = boxes.replaceFirst(Matcher.quoteReplacement(numbered.toString()));
            }
        }
        Matcher dotted = Pattern.compile("([^:;\\n.]{2,}?)\\s*[:：]\\s*\\.{3,}").matcher(text);
        StringBuffer filled = new StringBuffer();
        while (dotted.find()) {
            String name = fieldName(cleanLabel(dotted.group(1)));
            String value = tokenFields.contains(name) ? null : values.get(name);
            dotted.appendReplacement(filled, Matcher.quoteReplacement(value == null || value.isBlank()
                ? dotted.group() : dotted.group().substring(0, dotted.group().indexOf("..." )).stripTrailing() + value));
        }
        dotted.appendTail(filled);
        return filled.toString();
    }

    private String fillPattern(String text, String regex, String value) {
        if (value == null || value.isBlank()) return text;
        Matcher matcher = Pattern.compile(regex).matcher(text);
        return matcher.replaceFirst(Matcher.quoteReplacement(matcher.find(0) ? matcher.group(1) + value : value));
    }

    private void replaceParagraph(XWPFParagraph paragraph, String text) {
        List<XWPFRun> runs = paragraph.getRuns();
        if (runs.isEmpty()) { paragraph.createRun().setText(text); return; }
        String original = paragraph.getText();
        int[][] lcs = new int[original.length() + 1][text.length() + 1];
        for (int i = original.length() - 1; i >= 0; i--)
            for (int j = text.length() - 1; j >= 0; j--)
                lcs[i][j] = original.charAt(i) == text.charAt(j) ? 1 + lcs[i + 1][j + 1]
                    : Math.max(lcs[i + 1][j], lcs[i][j + 1]);
        List<StringBuilder> output = new ArrayList<>();
        int[] owner = new int[original.length() + 1];
        int offset = 0;
        for (int r = 0; r < runs.size(); r++) {
            output.add(new StringBuilder());
            for (int k = 0; k < runs.get(r).text().length() && offset < original.length(); k++) owner[offset++] = r;
        }
        owner[original.length()] = runs.size() - 1;
        int i = 0, j = 0;
        while (j < text.length()) {
            if (i < original.length() && original.charAt(i) == text.charAt(j)) {
                if (text.charAt(j) != '\t' && text.charAt(j) != '\n') output.get(owner[i]).append(text.charAt(j));
                i++; j++;
            } else if (i < original.length() && lcs[i + 1][j] >= lcs[i][j + 1]) i++;
            else output.get(owner[Math.max(0, i - 1)]).append(text.charAt(j++));
        }
        for (int r = 0; r < runs.size(); r++) {
            var ctr = runs.get(r).getCTR();
            while (ctr.sizeOfTArray() > 0) ctr.removeT(0);
            if (!output.get(r).isEmpty()) runs.get(r).setText(output.get(r).toString());
        }
    }

    private void insertAfterLabel(XWPFParagraph paragraph, String original, String label, String field, String value) {
        if (value == null || value.isBlank()) return;
        Matcher token = TOKEN.matcher(original);
        while (token.find()) if (token.group(1).equals(field)) return;
        Matcher originalMatch = anchorPattern(label).matcher(original);
        if (!originalMatch.find()) return;
        String following = original.substring(originalMatch.end());
        if (following.matches("^\\s*\\.{3,}.*") || following.stripLeading().startsWith("{{")) return;
        if (!following.isBlank() && !following.startsWith("\t")
            && !following.stripLeading().matches("^\\d+[.)].*")) return;
        Matcher match = anchorPattern(label).matcher(paragraph.getText());
        if (!match.find()) return;
        int position = match.end();
        int offset = 0;
        for (XWPFRun run : paragraph.getRuns()) {
            String text = run.text();
            if (text == null) text = "";
            if (position <= offset + text.length() && !text.isEmpty()) {
                int index = position - offset;
                run.setText(text.substring(0, index) + " " + value + text.substring(index), 0);
                return;
            }
            offset += text.length();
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
