package de.fred4jupiter.contacts.converter.web.hosting;

import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.boot.test.context.SpringBootTest;
import org.springframework.boot.webmvc.test.autoconfigure.AutoConfigureMockMvc;
import org.springframework.http.HttpStatus;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.test.context.DynamicPropertyRegistry;
import org.springframework.test.context.DynamicPropertySource;
import org.springframework.test.web.servlet.assertj.MockMvcTester;
import org.springframework.test.web.servlet.assertj.MvcTestResult;

import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.util.UUID;

import static org.assertj.core.api.Assertions.assertThat;

@SpringBootTest
@AutoConfigureMockMvc
class HostingControllerTest {

    private static final String GIGASET = "<?xml version=\"1.0\"?><!DOCTYPE LocalDirectory><list><entry surname=\"Müller\"/></list>";

    private static final String FRITZBOX = "<phonebooks><phonebook name=\"Familie\"/></phonebooks>";

    @TempDir
    static Path directory;

    @Autowired
    private MockMvcTester mvc;

    @DynamicPropertySource
    static void properties(DynamicPropertyRegistry registry) {
        registry.add("contacts-converter.hosting.directory", () -> directory.resolve("hosted").toString());
    }

    @Test
    void uploadReplaceAndDelete() {
        assertThat(mvc.get().uri("/hosting")).hasStatusOk();

        String page = upload("/hosting", GIGASET).getResponse().getRedirectedUrl();
        assertThat(page).matches("/hosting/[0-9a-f-]{36}");
        String url = page + "/phonebook.xml";
        assertThat(mvc.get().uri(page)).hasStatusOk().bodyText().contains("http://localhost" + url);
        assertThat(mvc.get().uri(url)).hasStatusOk().hasContentType("application/xml")
            .hasHeader("Content-Disposition", "attachment; filename=\"phonebook.xml\"")
            .body().isEqualTo(GIGASET.getBytes(StandardCharsets.UTF_8));

        assertThat(upload(page, FRITZBOX)).hasRedirectedUrl(page);
        assertThat(mvc.get().uri(url)).bodyText().isEqualTo(FRITZBOX);

        assertThat(upload(page, "<html/>")).hasRedirectedUrl(page);
        assertThat(mvc.get().uri(url)).bodyText().isEqualTo(FRITZBOX);

        assertThat(mvc.post().uri(page + "/delete")).hasRedirectedUrl("/hosting");
        assertThat(mvc.get().uri(url)).hasStatus(HttpStatus.NOT_FOUND);
        assertThat(mvc.get().uri(page)).hasStatus(HttpStatus.NOT_FOUND);
    }

    @Test
    void invalidFilesAreRejected() {
        assertRejected("");
        assertRejected("no xml");
        assertRejected("<html/>");
        assertRejected("<list><entry></list>");
        assertRejected("<!DOCTYPE list [<!ENTITY e SYSTEM \"file:///etc/passwd\">]><list>&e;</list>");
    }

    @Test
    void unknownFileCannotBeReplacedOrDeleted() {
        String page = "/hosting/" + UUID.randomUUID();

        assertThat(upload(page, GIGASET)).hasStatus(HttpStatus.NOT_FOUND);
        assertThat(mvc.post().uri(page + "/delete")).hasStatus(HttpStatus.NOT_FOUND);
    }

    private void assertRejected(String content) {
        MvcTestResult result = upload("/hosting", content);
        assertThat(result).hasStatus3xxRedirection().hasRedirectedUrl("/hosting");
        assertThat(result).flash().containsKey("globalMessage");
    }

    private MvcTestResult upload(String uri, String content) {
        return mvc.post().uri(uri).multipart()
            .file(new MockMultipartFile("xmlFile", "test.xml", null, content.getBytes(StandardCharsets.UTF_8)))
            .exchange();
    }
}
