package com.example.autofill;

import java.util.Map;
import org.springframework.http.CacheControl;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.ExceptionHandler;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestPart;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

@RestController
public class PreviewController {
    private final PreviewService previews;
    private final DocumentService documents;

    public PreviewController(PreviewService previews, DocumentService documents) {
        this.previews = previews;
        this.documents = documents;
    }

    @PostMapping(value = "/api/preview", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<byte[]> preview(@RequestPart("document") MultipartFile file) throws Exception {
        try (var document = documents.open(file)) { /* Validate the DOCX before conversion. */ }
        return ResponseEntity.ok().contentType(MediaType.APPLICATION_PDF).cacheControl(CacheControl.noStore())
            .header("Content-Disposition", "inline; filename=preview.pdf").body(previews.convert(file.getBytes()));
    }

    @ExceptionHandler({IllegalArgumentException.class, java.io.IOException.class})
    public ResponseEntity<Map<String, String>> error(Exception error) {
        return ResponseEntity.badRequest().body(Map.of("error", error.getMessage()));
    }
}
