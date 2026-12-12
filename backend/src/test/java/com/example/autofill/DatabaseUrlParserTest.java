package com.example.autofill;

import static org.junit.jupiter.api.Assertions.*;

import org.junit.jupiter.api.Test;

class DatabaseUrlParserTest {
    @Test
    void convertsPostgresUrlWithCredentialsAndSsl() {
        var result = DatabaseUrlParser.parse(
            "postgres://example_user:example_password@db.example.test:20209/defaultdb?sslmode=require",
            null, null);
        assertEquals("jdbc:postgresql://db.example.test:20209/defaultdb?sslmode=require", result.jdbcUrl());
        assertEquals("example_user", result.username());
        assertEquals("example_password", result.password());
    }

    @Test
    void acceptsEscapedSchemeAndPostgresqlAlias() {
        var escaped = DatabaseUrlParser.parse("postgres\\://user:pass@localhost:5432/testdb", null, null);
        assertEquals("jdbc:postgresql://localhost:5432/testdb", escaped.jdbcUrl());
        var alias = DatabaseUrlParser.parse("postgresql://user:pass@localhost/testdb", null, null);
        assertEquals("jdbc:postgresql://localhost/testdb", alias.jdbcUrl());
    }

    @Test
    void keepsJdbcUrlWithSeparateCredentials() {
        var result = DatabaseUrlParser.parse("jdbc:postgresql://localhost:5432/testdb?sslmode=require", "user", "pass");
        assertEquals("jdbc:postgresql://localhost:5432/testdb?sslmode=require", result.jdbcUrl());
        assertEquals("user", result.username());
        assertEquals("pass", result.password());
    }
}
