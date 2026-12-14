package com.example.autofill;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Comparator;
import java.util.List;
import java.util.concurrent.TimeUnit;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.stereotype.Service;

@Service
public class PreviewService {
    private final String executable;

    public PreviewService(@Value("${preview.office-executable:soffice}") String executable) {
        this.executable = executable;
    }

    public synchronized byte[] convert(byte[] docx) throws Exception {
        Path directory = Files.createTempDirectory("autofill-preview-");
        try {
            Path input = directory.resolve("document.docx");
            Path output = directory.resolve("document.pdf");
            Files.write(input, docx);
            ProcessBuilder command;
            if (System.getProperty("os.name").startsWith("Windows") && executable.equals("soffice")) {
                Path script = directory.resolve("convert.ps1");
                Files.writeString(script, """
                    param([string]$InputFile, [string]$OutputFile)
                    $ErrorActionPreference = 'Stop'
                    $word = $null
                    $doc = $null
                    try {
                        $word = New-Object -ComObject Word.Application
                        $word.Visible = $false
                        $word.DisplayAlerts = 0
                        $word.AutomationSecurity = 3
                        $doc = $word.Documents.Open($InputFile, $false, $true)
                        $doc.Repaginate()
                        $doc.ExportAsFixedFormat($OutputFile, 17)
                    } finally {
                        if ($null -ne $doc) { $doc.Close(0) }
                        if ($null -ne $word) { $word.Quit() }
                    }
                    """);
                command = new ProcessBuilder("powershell.exe", "-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden",
                    "-ExecutionPolicy", "Bypass", "-File", script.toString(), input.toString(), output.toString());
            } else {
                command = new ProcessBuilder(List.of(executable, "-env:UserInstallation=" + directory.resolve("profile").toUri(),
                    "--headless", "--norestore", "--convert-to", "pdf:writer_pdf_Export", "--outdir", directory.toString(), input.toString()));
            }
            Process process;
            try { process = command.redirectErrorStream(true).redirectOutput(ProcessBuilder.Redirect.DISCARD).start(); }
            catch (IOException error) { throw new IOException("Chưa có công cụ xem trước. Cài LibreOffice và cấu hình preview.office-executable.", error); }
            try {
                if (!process.waitFor(60, TimeUnit.SECONDS)) {
                    throw new IOException("Tạo bản xem thử quá lâu. Vui lòng thử lại.");
                }
                if (process.exitValue() != 0 || !Files.exists(output))
                    throw new IOException("Không thể tạo bản xem thử. Kiểm tra công cụ Word hoặc LibreOffice trên máy chủ.");
                byte[] pdf = Files.readAllBytes(output);
                if (pdf.length < 5 || !new String(pdf, 0, 5, java.nio.charset.StandardCharsets.US_ASCII).equals("%PDF-"))
                    throw new IOException("Bản xem thử không hợp lệ.");
                return pdf;
            } finally {
                if (process.isAlive()) {
                    process.descendants().forEach(child -> child.destroyForcibly());
                    process.destroyForcibly();
                    process.waitFor(5, TimeUnit.SECONDS);
                }
            }
        } finally {
            try (var files = Files.walk(directory)) {
                for (Path file : files.sorted(Comparator.reverseOrder()).toList()) Files.deleteIfExists(file);
            }
        }
    }
}
