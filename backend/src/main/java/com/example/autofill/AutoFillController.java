package com.example.autofill;

import com.fasterxml.jackson.core.type.TypeReference;
import com.fasterxml.jackson.databind.ObjectMapper;
import java.nio.charset.StandardCharsets;
import java.util.List;
import java.util.Map;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.ExceptionHandler;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PathVariable;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RequestPart;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

@RestController
public class AutoFillController {
    private final PatientParser parser;
    private final DocumentService documents;
    private final DocumentRepository repository;
    private final ObjectMapper mapper;

    public AutoFillController(PatientParser parser, DocumentService documents, DocumentRepository repository, ObjectMapper mapper) {
        this.parser = parser;
        this.documents = documents;
        this.repository = repository;
        this.mapper = mapper;
    }

    @GetMapping("/api/health")
    public Map<String, String> health() { return Map.of("status", "ok"); }

    @PostMapping(value = "/api/patients", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public Map<String, List<Map<String, String>>> patients(@RequestPart("file") MultipartFile file) throws Exception {
        return Map.of("rows", parser.parse(file));
    }

    @PostMapping(value = "/api/documents", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public Map<String, Object> upload(@RequestPart("template") MultipartFile template) throws Exception {
        if (template.isEmpty()) throw new IllegalArgumentException("Chọn mẫu Word .docx");
        String name = template.getOriginalFilename();
        if (name == null || !name.toLowerCase().endsWith(".docx")) throw new IllegalArgumentException("Mẫu phải là file .docx");
        name = name.replace('\\', '/');
        name = name.substring(name.lastIndexOf('/') + 1).trim();
        if (name.isBlank() || name.length() > 255) throw new IllegalArgumentException("Tên file không hợp lệ");
        List<DocumentService.Field> fields;
        String mode;
        try (XWPFDocument document = documents.open(template)) {
            fields = documents.fields(document);
            mode = documents.hasPlaceholders(document) ? "placeholders" : "dotted";
        }
        var stored = repository.save(name, template.getBytes());
        return Map.of("id", stored.id(), "fileName", stored.fileName(), "version", stored.version(),
            "createdAt", stored.createdAt(), "fields", fields, "fieldCount", fields.size(), "mode", mode);
    }

    @GetMapping("/api/documents")
    public List<DocumentRepository.DocumentSummary> listDocuments() {
        return repository.list();
    }

    @GetMapping("/api/documents/{id}")
    public Map<String, Object> document(@PathVariable long id) throws Exception {
        var stored = repository.find(id);
        try (XWPFDocument document = documents.open(stored.content())) {
            List<DocumentService.Field> fields = documents.fields(document);
            return Map.of("id", stored.id(), "fileName", stored.fileName(), "version", stored.version(),
                "createdAt", stored.createdAt(), "fields", fields, "fieldCount", fields.size(),
                "mode", documents.hasPlaceholders(document) ? "placeholders" : "dotted");
        }
    }

    @PostMapping(value = "/api/generate", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<byte[]> generate(@RequestParam("documentId") long documentId,
                                           @RequestParam("values") String valuesJson) throws Exception {
        Map<String, String> values = mapper.readValue(valuesJson, new TypeReference<>() {});
        byte[] bytes;
        var stored = repository.find(documentId);
        try (XWPFDocument document = documents.open(stored.content())) {
            bytes = documents.generate(document, values);
        }
        String name = values.getOrDefault("ho_ten", "benh_nhan").replaceAll("[^\\p{L}\\p{N}_-]+", "_");
        ContentDisposition disposition = ContentDisposition.attachment()
            .filename("Benh_an_" + name + ".docx", StandardCharsets.UTF_8).build();
        return ResponseEntity.ok().header(HttpHeaders.CONTENT_DISPOSITION, disposition.toString())
            .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
            .body(bytes);
    }

    @ExceptionHandler({IllegalArgumentException.class, java.io.IOException.class})
    public ResponseEntity<Map<String, String>> handle(Exception exception) {
        return ResponseEntity.badRequest().body(Map.of("error", exception.getMessage() == null ? "File không hợp lệ" : exception.getMessage()));
    }
}
