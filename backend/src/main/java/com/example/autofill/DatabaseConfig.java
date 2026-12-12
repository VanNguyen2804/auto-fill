package com.example.autofill;

import com.zaxxer.hikari.HikariConfig;
import com.zaxxer.hikari.HikariDataSource;
import javax.sql.DataSource;
import org.springframework.core.env.Environment;
import org.springframework.context.annotation.Bean;
import org.springframework.context.annotation.Configuration;

@Configuration
public class DatabaseConfig {
    @Bean
    DataSource dataSource(Environment environment) {
        String url = environment.getProperty("SPRING_DATASOURCE_URL");
        if (url == null || url.isBlank()) url = environment.getProperty("spring.datasource.url");
        String username = environment.getProperty("SPRING_DATASOURCE_USERNAME");
        String password = environment.getProperty("SPRING_DATASOURCE_PASSWORD");
        DatabaseUrlParser.Connection connection = DatabaseUrlParser.parse(url, username, password);
        HikariConfig config = new HikariConfig();
        config.setDriverClassName("org.postgresql.Driver");
        config.setJdbcUrl(connection.jdbcUrl());
        config.setUsername(connection.username() == null || connection.username().isBlank()
            ? environment.getProperty("spring.datasource.username") : connection.username());
        config.setPassword(connection.password() == null || connection.password().isBlank()
            ? environment.getProperty("spring.datasource.password") : connection.password());
        config.setMaximumPoolSize(5);
        return new HikariDataSource(config);
    }
}
