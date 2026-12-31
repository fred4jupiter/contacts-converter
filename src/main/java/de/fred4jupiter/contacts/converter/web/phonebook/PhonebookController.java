package de.fred4jupiter.contacts.converter.web.phonebook;

import de.fred4jupiter.contacts.converter.excel.ExcelImportException;
import de.fred4jupiter.contacts.converter.excel.ExcelReader;
import de.fred4jupiter.contacts.converter.excel.ExcelTable;
import de.fred4jupiter.contacts.converter.phonebook.ColumnMappingSuggester;
import de.fred4jupiter.contacts.converter.phonebook.ContactConverter;
import de.fred4jupiter.contacts.converter.phonebook.ContactField;
import de.fred4jupiter.contacts.converter.phonebook.ConversionResult;
import de.fred4jupiter.contacts.converter.phonebook.FritzboxPhonebookWriter;
import de.fred4jupiter.contacts.converter.phonebook.GigasetPhonebookWriter;
import de.fred4jupiter.contacts.converter.phonebook.GoogleContactsWriter;
import de.fred4jupiter.contacts.converter.phonebook.InvalidMappingException;
import de.fred4jupiter.contacts.converter.phonebook.LdifWriter;
import de.fred4jupiter.contacts.converter.phonebook.OpenLdapWriter;
import de.fred4jupiter.contacts.converter.phonebook.VcardWriter;
import de.fred4jupiter.contacts.converter.web.WebMessageUtil;
import org.apache.commons.lang3.StringUtils;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.WebDataBinder;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.InitBinder;
import org.springframework.web.bind.annotation.ModelAttribute;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.SessionAttributes;
import org.springframework.web.bind.support.SessionStatus;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.web.servlet.mvc.support.RedirectAttributes;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.time.Instant;

/**
 * Converts an Excel sheet to a FRITZ!Box or Gigaset phone book, to vCards, to an LDIF file or to a CSV file for Google Contacts
 * in three steps: upload the file, map the columns to the contact fields and download the converted file.
 */
@Controller
@RequestMapping("/phonebook")
@SessionAttributes(PhonebookController.COMMAND_NAME)
public class PhonebookController {

    static final String COMMAND_NAME = "phonebookCommand";

    static final String DOWNLOAD_FILE_NAME = "phonebook_fritzbox.xml";

    static final String GIGASET_DOWNLOAD_FILE_NAME = "phonebook_gigaset.xml";

    static final String VCARD_DOWNLOAD_FILE_NAME = "contacts.vcf";

    static final String GOOGLE_DOWNLOAD_FILE_NAME = "contacts_google.csv";

    static final String LDIF_DOWNLOAD_FILE_NAME = "contacts.ldif";

    static final String OPENLDAP_DOWNLOAD_FILE_NAME = "contacts_openldap.ldif";

    private static final MediaType VCARD_MEDIA_TYPE = new MediaType("text", "vcard", StandardCharsets.UTF_8);

    private static final MediaType CSV_MEDIA_TYPE = new MediaType("text", "csv", StandardCharsets.UTF_8);

    private static final MediaType LDIF_MEDIA_TYPE = new MediaType("text", "x-ldif", StandardCharsets.UTF_8);

    private static final Logger LOG = LoggerFactory.getLogger(PhonebookController.class);

    private static final String PAGE = "phonebook/convert";

    private static final String REDIRECT_TO_PAGE = "redirect:/phonebook";

    private static final int PREVIEW_ROWS = 10;

    private final ExcelReader excelReader;

    private final ColumnMappingSuggester columnMappingSuggester;

    private final ContactConverter contactConverter;

    private final FritzboxPhonebookWriter phonebookWriter;

    private final GigasetPhonebookWriter gigasetPhonebookWriter;

    private final VcardWriter vcardWriter;

    private final GoogleContactsWriter googleContactsWriter;

    private final LdifWriter ldifWriter;

    private final OpenLdapWriter openLdapWriter;

    private final WebMessageUtil webMessageUtil;

    public PhonebookController(ExcelReader excelReader, ColumnMappingSuggester columnMappingSuggester, ContactConverter contactConverter,
                               FritzboxPhonebookWriter phonebookWriter, GigasetPhonebookWriter gigasetPhonebookWriter,
                               VcardWriter vcardWriter, GoogleContactsWriter googleContactsWriter, LdifWriter ldifWriter,
                               OpenLdapWriter openLdapWriter, WebMessageUtil webMessageUtil) {
        this.excelReader = excelReader;
        this.columnMappingSuggester = columnMappingSuggester;
        this.contactConverter = contactConverter;
        this.phonebookWriter = phonebookWriter;
        this.gigasetPhonebookWriter = gigasetPhonebookWriter;
        this.vcardWriter = vcardWriter;
        this.googleContactsWriter = googleContactsWriter;
        this.ldifWriter = ldifWriter;
        this.openLdapWriter = openLdapWriter;
        this.webMessageUtil = webMessageUtil;
    }

    /**
     * Only the column mapping, the phone book name and the LDAP base DN can be changed by the user, the uploaded sheet is kept in the session.
     */
    @InitBinder(COMMAND_NAME)
    public void initBinder(WebDataBinder binder) {
        binder.setAllowedFields("columnMappings*", "phonebookName", "ldapBaseDn");
    }

    @ModelAttribute(COMMAND_NAME)
    public PhonebookCommand initCommand() {
        return new PhonebookCommand();
    }

    @GetMapping
    public String showPage(@ModelAttribute(COMMAND_NAME) PhonebookCommand command, Model model) {
        model.addAttribute("availableFields", ContactField.values());
        if (command.isUploaded()) {
            model.addAttribute("previewRows", command.getTable().firstRows(PREVIEW_ROWS));
        }
        return PAGE;
    }

    @PostMapping("/upload")
    public String upload(@ModelAttribute(COMMAND_NAME) PhonebookCommand command,
                         @RequestParam(value = "excelFile", required = false) MultipartFile excelFile, RedirectAttributes redirect) {
        if (excelFile == null || excelFile.isEmpty()) {
            webMessageUtil.addErrorMsg(redirect, "phonebook.msg.noFileGiven");
            return REDIRECT_TO_PAGE;
        }

        try {
            ExcelTable table = excelReader.read(excelFile.getBytes());
            command.setUpload(excelFile.getOriginalFilename(), table, columnMappingSuggester.suggestMapping(table));
            webMessageUtil.addInfoMsg(redirect, "phonebook.msg.uploaded", table.rowCount());
        } catch (ExcelImportException e) {
            LOG.info("Could not import Excel file: {}", e.getMessage());
            webMessageUtil.addErrorMsg(redirect, e.getMsgKey());
        } catch (IOException e) {
            LOG.error("Could not read uploaded file: {}", e.getMessage(), e);
            webMessageUtil.addErrorMsg(redirect, "phonebook.msg.unreadableFile");
        }
        return REDIRECT_TO_PAGE;
    }

    @PostMapping("/convert")
    public String convert(@ModelAttribute(COMMAND_NAME) PhonebookCommand command, RedirectAttributes redirect) {
        if (!command.isUploaded()) {
            webMessageUtil.addErrorMsg(redirect, "phonebook.msg.noFileGiven");
            return REDIRECT_TO_PAGE;
        }

        command.setResult(null);
        command.setPhonebookName(StringUtils.defaultIfBlank(command.getPhonebookName(), PhonebookCommand.DEFAULT_PHONEBOOK_NAME).trim());
        command.setLdapBaseDn(StringUtils.defaultIfBlank(command.getLdapBaseDn(), PhonebookCommand.DEFAULT_LDAP_BASE_DN).trim());
        if (!OpenLdapWriter.isValidBaseDn(command.getLdapBaseDn())) {
            webMessageUtil.addErrorMsg(redirect, "phonebook.msg.invalidLdapBaseDn");
            return REDIRECT_TO_PAGE;
        }
        try {
            ConversionResult result = contactConverter.convert(command.getTable(), command.getColumnMappings());
            command.setResult(result);
            if (result.contacts().isEmpty()) {
                webMessageUtil.addErrorMsg(redirect, "phonebook.msg.noContacts");
            } else {
                webMessageUtil.addInfoMsg(redirect, "phonebook.msg.converted", result.contacts().size());
            }
        } catch (InvalidMappingException e) {
            webMessageUtil.addErrorMsg(redirect, e.getMsgKey());
        }
        return REDIRECT_TO_PAGE;
    }

    @GetMapping("/download")
    public ResponseEntity<byte[]> download(@ModelAttribute(value = COMMAND_NAME, binding = false) PhonebookCommand command) {
        if (!hasContacts(command)) {
            return ResponseEntity.notFound().build();
        }

        byte[] xml = phonebookWriter.write(command.getPhonebookName(), command.getResult().contacts(), Instant.now());
        return fileDownload(xml, MediaType.APPLICATION_XML, DOWNLOAD_FILE_NAME);
    }

    @GetMapping("/download/gigaset")
    public ResponseEntity<byte[]> downloadGigaset(@ModelAttribute(value = COMMAND_NAME, binding = false) PhonebookCommand command) {
        if (!hasContacts(command)) {
            return ResponseEntity.notFound().build();
        }

        byte[] xml = gigasetPhonebookWriter.write(command.getResult().contacts());
        return fileDownload(xml, MediaType.APPLICATION_XML, GIGASET_DOWNLOAD_FILE_NAME);
    }

    @GetMapping("/download/vcard")
    public ResponseEntity<byte[]> downloadVcard(@ModelAttribute(value = COMMAND_NAME, binding = false) PhonebookCommand command) {
        if (!hasContacts(command)) {
            return ResponseEntity.notFound().build();
        }

        return fileDownload(vcardWriter.write(command.getResult().contacts()), VCARD_MEDIA_TYPE, VCARD_DOWNLOAD_FILE_NAME);
    }

    @GetMapping("/download/google")
    public ResponseEntity<byte[]> downloadGoogle(@ModelAttribute(value = COMMAND_NAME, binding = false) PhonebookCommand command) {
        if (!hasContacts(command)) {
            return ResponseEntity.notFound().build();
        }

        return fileDownload(googleContactsWriter.write(command.getResult().contacts()), CSV_MEDIA_TYPE, GOOGLE_DOWNLOAD_FILE_NAME);
    }

    @GetMapping("/download/ldif")
    public ResponseEntity<byte[]> downloadLdif(@ModelAttribute(value = COMMAND_NAME, binding = false) PhonebookCommand command) {
        if (!hasContacts(command)) {
            return ResponseEntity.notFound().build();
        }

        return fileDownload(ldifWriter.write(command.getResult().contacts()), LDIF_MEDIA_TYPE, LDIF_DOWNLOAD_FILE_NAME);
    }

    @GetMapping("/download/openldap")
    public ResponseEntity<byte[]> downloadOpenLdap(@ModelAttribute(value = COMMAND_NAME, binding = false) PhonebookCommand command) {
        if (!hasContacts(command)) {
            return ResponseEntity.notFound().build();
        }

        byte[] ldif = openLdapWriter.write(command.getResult().contacts(), command.getLdapBaseDn());
        return fileDownload(ldif, LDIF_MEDIA_TYPE, OPENLDAP_DOWNLOAD_FILE_NAME);
    }

    private boolean hasContacts(PhonebookCommand command) {
        return command.isConverted() && !command.getResult().contacts().isEmpty();
    }

    private ResponseEntity<byte[]> fileDownload(byte[] content, MediaType contentType, String fileName) {
        return ResponseEntity.ok()
            .contentType(contentType)
            .header(HttpHeaders.CONTENT_DISPOSITION, ContentDisposition.attachment().filename(fileName).build().toString())
            .body(content);
    }

    @GetMapping("/reset")
    public String reset(SessionStatus sessionStatus) {
        sessionStatus.setComplete();
        return REDIRECT_TO_PAGE;
    }
}
