package com.example.autofill;

import java.net.URI;

final class DatabaseUrlParser {
    record Connection(String jdbcUrl, String username, String password) {}

    private DatabaseUrlParser() {}

    static Connection parse(String configuredUrl, String configuredUsername, String configuredPassword) {
        if (configuredUrl == null || configuredUrl.isBlank())
            throw new IllegalArgumentException("Chưa cấu hình SPRING_DATASOURCE_URL");
        String url = configuredUrl.trim()
            .replaceFirst("^postgres\\\\://", "postgres://")
            .replaceFirst("^postgresql\\\\://", "postgresql://");
        if (url.startsWith("jdbc:postgresql://"))
            return new Connection(url, configuredUsername, configuredPassword);
        if (!url.startsWith("postgres://") && !url.startsWith("postgresql://"))
            throw new IllegalArgumentException("SPRING_DATASOURCE_URL phải là JDBC URL hoặc postgres:// URL");
        try {
            URI uri = URI.create(url);
            if (uri.getHost() == null || uri.getRawPath() == null || uri.getRawPath().length() < 2)
                throw new IllegalArgumentException("Database URL thiếu host hoặc tên database");
            String jdbcUrl = "jdbc:postgresql://" + uri.getHost()
                + (uri.getPort() < 0 ? "" : ":" + uri.getPort())
                + uri.getRawPath()
                + (uri.getRawQuery() == null ? "" : "?" + uri.getRawQuery());
            String username = configuredUsername;
            String password = configuredPassword;
            String userInfo = uri.getUserInfo();
            if (userInfo != null && !userInfo.isBlank()) {
                String[] parts = userInfo.split(":", 2);
                username = parts[0];
                if (parts.length > 1) password = parts[1];
            }
            return new Connection(jdbcUrl, username, password);
        } catch (IllegalArgumentException exception) {
            throw new IllegalArgumentException("SPRING_DATASOURCE_URL không hợp lệ", exception);
        }
    }
}
