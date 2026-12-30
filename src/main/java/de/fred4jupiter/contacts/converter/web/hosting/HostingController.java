package de.fred4jupiter.contacts.converter.web.hosting;

import de.fred4jupiter.contacts.converter.hosting.HostedPhonebookStore;
import de.fred4jupiter.contacts.converter.hosting.InvalidPhonebookFileException;
import de.fred4jupiter.contacts.converter.web.WebMessageUtil;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.http.CacheControl;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PathVariable;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.web.server.ResponseStatusException;
import org.springframework.web.servlet.mvc.support.RedirectAttributes;
import org.springframework.web.servlet.support.ServletUriComponentsBuilder;

import java.io.IOException;
import java.util.UUID;

/**
 * Hosts uploaded phone book XML files. Each file has its own page that shows the download URL and allows to replace the
 * file (keeping the URL) or to delete it.
 */
@Controller
@RequestMapping("/hosting")
public class HostingController {

    static final String FILE_NAME = "phonebook.xml";

    private static final Logger LOG = LoggerFactory.getLogger(HostingController.class);

    private static final String PAGE = "hosting/hosting";

    private static final String REDIRECT_TO_PAGE = "redirect:/hosting";

    private final HostedPhonebookStore store;

    private final WebMessageUtil webMessageUtil;

    public HostingController(HostedPhonebookStore store, WebMessageUtil webMessageUtil) {
        this.store = store;
        this.webMessageUtil = webMessageUtil;
    }

    @GetMapping
    public String showUploadPage() {
        return PAGE;
    }

    @GetMapping("/{id}")
    public String showHostedFile(@PathVariable("id") UUID id, Model model) {
        if (!store.exists(id)) {
            throw notFound();
        }
        model.addAttribute("fileId", id);
        model.addAttribute("downloadUrl", ServletUriComponentsBuilder.fromCurrentContextPath()
            .pathSegment("hosting", id.toString(), FILE_NAME).toUriString());
        return PAGE;
    }

    @PostMapping
    public String upload(@RequestParam(value = "xmlFile", required = false) MultipartFile xmlFile, RedirectAttributes redirect) {
        return store(null, xmlFile, redirect);
    }

    @PostMapping("/{id}")
    public String replace(@PathVariable("id") UUID id, @RequestParam(value = "xmlFile", required = false) MultipartFile xmlFile,
                          RedirectAttributes redirect) {
        return store(id, xmlFile, redirect);
    }

    @PostMapping("/{id}/delete")
    public String delete(@PathVariable("id") UUID id, RedirectAttributes redirect) throws IOException {
        if (!store.delete(id)) {
            throw notFound();
        }
        webMessageUtil.addInfoMsg(redirect, "hosting.msg.deleted");
        return REDIRECT_TO_PAGE;
    }

    @GetMapping("/{id}/" + FILE_NAME)
    public ResponseEntity<byte[]> download(@PathVariable("id") UUID id) throws IOException {
        byte[] xml = store.read(id).orElseThrow(this::notFound);
        return ResponseEntity.ok()
            .contentType(MediaType.APPLICATION_XML)
            .cacheControl(CacheControl.noCache())
            // never displayed by the browser, because an uploaded XML file may contain scripts
            .header(HttpHeaders.CONTENT_DISPOSITION, ContentDisposition.attachment().filename(FILE_NAME).build().toString())
            .header("X-Content-Type-Options", "nosniff")
            .body(xml);
    }

    /**
     * @param id the file to replace, null for a new file
     */
    private String store(UUID id, MultipartFile xmlFile, RedirectAttributes redirect) {
        String currentPage = id == null ? REDIRECT_TO_PAGE : REDIRECT_TO_PAGE + "/" + id;
        if (xmlFile == null || xmlFile.isEmpty()) {
            webMessageUtil.addErrorMsg(redirect, "hosting.msg.noFileGiven");
            return currentPage;
        }

        try {
            if (id == null) {
                UUID newId = store.add(xmlFile.getBytes());
                webMessageUtil.addInfoMsg(redirect, "hosting.msg.uploaded");
                return REDIRECT_TO_PAGE + "/" + newId;
            }
            if (!store.replace(id, xmlFile.getBytes())) {
                throw notFound();
            }
            webMessageUtil.addInfoMsg(redirect, "hosting.msg.replaced");
        } catch (InvalidPhonebookFileException e) {
            LOG.info("Uploaded phone book was rejected: {}", e.getMessage());
            webMessageUtil.addErrorMsg(redirect, "hosting.msg.invalidFile");
        } catch (IOException e) {
            LOG.error("Could not store uploaded phone book: {}", e.getMessage(), e);
            webMessageUtil.addErrorMsg(redirect, "hosting.msg.notStored");
        }
        return currentPage;
    }

    private ResponseStatusException notFound() {
        return new ResponseStatusException(HttpStatus.NOT_FOUND);
    }
}
