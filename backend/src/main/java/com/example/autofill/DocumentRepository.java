package com.example.autofill;

import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.time.Instant;
import java.util.List;
import org.springframework.jdbc.core.JdbcTemplate;
import org.springframework.jdbc.core.RowMapper;
import org.springframework.jdbc.support.GeneratedKeyHolder;
import org.springframework.jdbc.support.KeyHolder;
import org.springframework.stereotype.Repository;
import org.springframework.transaction.annotation.Transactional;
import jakarta.annotation.PostConstruct;

@Repository
public class DocumentRepository {
    public record StoredDocument(long id, String fileName, int version, Instant createdAt, byte[] content) {}
    public record DocumentSummary(long id, String fileName, int version, Instant createdAt, String kind) {}

    private final JdbcTemplate jdbc;

    public DocumentRepository(JdbcTemplate jdbc) { this.jdbc = jdbc; }

    @PostConstruct
    public void ensureTable() {
        jdbc.execute("""
            CREATE TABLE IF NOT EXISTS document (
                id BIGSERIAL PRIMARY KEY,
                file_name VARCHAR(255) NOT NULL,
                version INTEGER NOT NULL,
                content BYTEA NOT NULL,
                created_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
                CONSTRAINT uq_document_file_version UNIQUE (file_name, version)
            )
            """);
        jdbc.execute("ALTER TABLE document ADD COLUMN IF NOT EXISTS kind VARCHAR(20) NOT NULL DEFAULT 'medical'");
        jdbc.update("UPDATE document SET kind = 'treatment' WHERE file_name = 'Mẫu tờ điều trị.docx'");
        try (var stream = new org.springframework.core.io.ClassPathResource("templates/treatment.docx").getInputStream()) {
            jdbc.update("""
                INSERT INTO document (file_name, version, content, kind)
                VALUES (?, 1, ?, 'treatment')
                ON CONFLICT (file_name, version) DO UPDATE SET content = EXCLUDED.content, kind = 'treatment'
                """, "Mẫu tờ điều trị.docx", stream.readAllBytes());
        } catch (java.io.IOException exception) {
            throw new IllegalStateException("Không đọc được mẫu tờ điều trị bản 1", exception);
        }
    }

    @Transactional
    public StoredDocument save(String fileName, byte[] content) {
        return save(fileName, content, "medical");
    }

    @Transactional
    public StoredDocument save(String fileName, byte[] content, String kind) {
        // Serialize uploads for the same name, including concurrent Render workers.
        jdbc.query("SELECT pg_advisory_xact_lock(hashtext(?))", rs -> { }, fileName);
        Integer latest = jdbc.queryForObject("SELECT COALESCE(MAX(version), 0) FROM document WHERE file_name = ?", Integer.class, fileName);
        int version = latest + 1;
        KeyHolder holder = new GeneratedKeyHolder();
        jdbc.update(connection -> {
            var statement = connection.prepareStatement(
                "INSERT INTO document (file_name, version, content) VALUES (?, ?, ?)", new String[]{"id"});
            statement.setString(1, fileName);
            statement.setInt(2, version);
            statement.setBytes(3, content);
            return statement;
        }, holder);
        long id = holder.getKey().longValue();
        jdbc.update("UPDATE document SET kind = ? WHERE id = ?", kind, id);
        return find(id);
    }

    public StoredDocument find(long id) {
        return jdbc.query("SELECT id, file_name, version, created_at, content FROM document WHERE id = ?",
            (rs, row) -> new StoredDocument(rs.getLong("id"), rs.getString("file_name"),
                rs.getInt("version"), rs.getTimestamp("created_at").toInstant(), rs.getBytes("content")), id)
            .stream().findFirst().orElseThrow(() -> new IllegalArgumentException("Không tìm thấy phiên bản mẫu Word"));
    }

    public List<DocumentSummary> list() {
        return jdbc.query("SELECT id, file_name, version, created_at, kind FROM document ORDER BY created_at DESC, id DESC",
            (rs, row) -> new DocumentSummary(rs.getLong("id"), rs.getString("file_name"),
                rs.getInt("version"), rs.getTimestamp("created_at").toInstant(), rs.getString("kind")));
    }
}
