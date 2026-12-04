package demo.warehouse;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.Map;

import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.ResponseStatus;
import org.springframework.web.bind.annotation.RestController;

@RestController
@RequestMapping("/api/templates")
public class TemplateController {
    private static final Path TEMPLATE = Path.of("public", "templates", "demo.sjs");

    @PostMapping(value = "/demo.sjs", consumes = MediaType.APPLICATION_OCTET_STREAM_VALUE)
    @ResponseStatus(HttpStatus.CREATED)
    public Map<String, Object> save(@RequestBody byte[] content) throws IOException {
        if (content.length < 4 || content[0] != 'P' || content[1] != 'K') {
            throw new IllegalArgumentException("SJS 文件格式无效");
        }
        Files.createDirectories(TEMPLATE.getParent());
        Path temp = Files.createTempFile(TEMPLATE.getParent(), "template-", ".sjs");
        try {
            Files.write(temp, content);
            Files.move(temp, TEMPLATE, StandardCopyOption.REPLACE_EXISTING);
        } finally {
            Files.deleteIfExists(temp);
        }
        return Map.of("size", content.length);
    }
}
