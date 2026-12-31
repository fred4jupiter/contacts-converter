package de.fred4jupiter.contacts.converter.web.phonebook;

import org.junit.jupiter.api.Test;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.boot.test.context.SpringBootTest;
import org.springframework.boot.webmvc.test.autoconfigure.AutoConfigureMockMvc;
import org.springframework.core.io.ClassPathResource;
import org.springframework.http.HttpStatus;
import org.springframework.mock.web.MockHttpSession;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.test.web.servlet.assertj.MockMvcTester;
import org.springframework.test.web.servlet.assertj.MvcTestResult;

import java.io.IOException;
import java.util.Locale;

import static org.assertj.core.api.Assertions.assertThat;

@SpringBootTest
@AutoConfigureMockMvc
class PhonebookControllerTest {

    @Autowired
    private MockMvcTester mvc;

    private final MockHttpSession session = new MockHttpSession();

    @Test
    void homeRedirectsToPhonebook() {
        assertThat(mvc.get().uri("/")).hasStatus3xxRedirection().hasRedirectedUrl("/phonebook");
    }

    @Test
    void laterStepsAreLockedWithoutUpload() {
        assertThat(mvc.get().uri("/phonebook").locale(Locale.ENGLISH)).hasStatusOk()
            .bodyText().contains("Upload an Excel file first.", "Convert the contacts first.");
        assertThat(mvc.get().uri("/phonebook/download")).hasStatus(HttpStatus.NOT_FOUND);
        assertThat(mvc.get().uri("/phonebook/download/gigaset")).hasStatus(HttpStatus.NOT_FOUND);
        assertThat(mvc.get().uri("/phonebook/download/vcard")).hasStatus(HttpStatus.NOT_FOUND);
        assertThat(mvc.get().uri("/phonebook/download/google")).hasStatus(HttpStatus.NOT_FOUND);
        assertThat(mvc.get().uri("/phonebook/download/ldif")).hasStatus(HttpStatus.NOT_FOUND);
        assertThat(mvc.get().uri("/phonebook/download/openldap")).hasStatus(HttpStatus.NOT_FOUND);
    }

    @Test
    void uploadConvertAndDownloadExample() throws IOException {
        uploadExample();
        assertThat(mvc.get().uri("/phonebook").session(session).locale(Locale.ENGLISH)).hasStatusOk()
            .bodyText().contains("phonebook-example.xlsx", "Feuerstein, Alf", "Column F (no header)");

        convert("LAST_AND_FIRST_NAME", "STREET", "POSTAL_CODE", "CITY", "HOME_AREA_CODE", "HOME_NUMBER", "MOBILE_AREA_CODE", "MOBILE_NUMBER", "");
        assertThat(mvc.get().uri("/phonebook").session(session).locale(Locale.GERMAN)).hasStatusOk()
            .bodyText().contains("Importierte Kontakte: 1 (Zeilen in der Excel-Datei: 1)", "<td>Feuerstein</td>", "<td>Alf</td>", "<td>Sonstwostr. 1</td>", "<td>12345</td>", "<td>Berlin</td>", "023456546548", "FRITZ!Box-XML-Datei herunterladen", "Gigaset-XML-Datei herunterladen",
                "vCard-Datei herunterladen", "Google-Kontakte-CSV-Datei herunterladen", "LDIF-Datei herunterladen");

        MvcTestResult download = mvc.get().uri("/phonebook/download").session(session).exchange();
        assertThat(download).hasStatusOk().hasContentType("application/xml")
            .hasHeader("Content-Disposition", "attachment; filename=\"phonebook_fritzbox.xml\"");
        assertThat(download).bodyText().contains("<phonebook name=\"Familie\">", "<realName>Feuerstein, Alf</realName>",
            ">023456546548</number>", ">016545678345</number>");

        MvcTestResult gigaset = mvc.get().uri("/phonebook/download/gigaset").session(session).exchange();
        assertThat(gigaset).hasStatusOk().hasContentType("application/xml")
            .hasHeader("Content-Disposition", "attachment; filename=\"phonebook_gigaset.xml\"");
        assertThat(gigaset).bodyText().contains("<!DOCTYPE LocalDirectory>", "surname=\"Feuerstein\" name=\"Alf\"",
            "home1=\"023456546548\"");

        MvcTestResult vcard = mvc.get().uri("/phonebook/download/vcard").session(session).exchange();
        assertThat(vcard).hasStatusOk().hasContentType("text/vcard;charset=UTF-8")
            .hasHeader("Content-Disposition", "attachment; filename=\"contacts.vcf\"");
        assertThat(vcard).bodyText().contains("N:Feuerstein;Alf;;;", "FN:Alf Feuerstein",
            "TEL;TYPE=HOME,VOICE:023456546548", "TEL;TYPE=CELL:016545678345");

        MvcTestResult google = mvc.get().uri("/phonebook/download/google").session(session).exchange();
        assertThat(google).hasStatusOk().hasContentType("text/csv;charset=UTF-8")
            .hasHeader("Content-Disposition", "attachment; filename=\"contacts_google.csv\"");
        assertThat(google).bodyText().contains("Alf,Feuerstein,,,Home,023456546548,Mobile,016545678345,,,Home,Sonstwostr. 1,Berlin,");

        MvcTestResult ldif = mvc.get().uri("/phonebook/download/ldif").session(session).exchange();
        assertThat(ldif).hasStatusOk().hasContentType("text/x-ldif;charset=UTF-8")
            .hasHeader("Content-Disposition", "attachment; filename=\"contacts.ldif\"");
        assertThat(ldif).bodyText().contains("dn: cn=Alf Feuerstein", "homePhone: 023456546548", "mozillaHomeStreet: Sonstwostr. 1");

        MvcTestResult openLdap = mvc.get().uri("/phonebook/download/openldap").session(session).exchange();
        assertThat(openLdap).hasStatusOk().hasContentType("text/x-ldif;charset=UTF-8")
            .hasHeader("Content-Disposition", "attachment; filename=\"contacts_openldap.ldif\"");
        assertThat(openLdap).bodyText().contains("dn: cn=Alf Feuerstein,ou=people,dc=test", "street: Sonstwostr. 1");
    }

    @Test
    void invalidLdapBaseDnIsRejected() throws IOException {
        uploadExample();

        assertThat(mvc.post().uri("/phonebook/convert").session(session).param("ldapBaseDn", "people")
            .param("columnMappings[0]", "NAME").param("columnMappings[5]", "HOME_NUMBER")).hasStatus3xxRedirection();

        assertThat(mvc.get().uri("/phonebook/download/openldap").session(session)).hasStatus(HttpStatus.NOT_FOUND);
    }

    @Test
    void invalidMappingIsRejectedAndDiscardsPreviousResult() throws IOException {
        uploadExample();
        convert("NAME", "", "", "", "", "HOME_NUMBER", "", "", "");
        convert("", "", "", "", "", "HOME_NUMBER", "", "", "");

        assertThat(mvc.get().uri("/phonebook/download").session(session)).hasStatus(HttpStatus.NOT_FOUND);
    }

    @Test
    void uploadWithoutFileIsRejected() {
        MvcTestResult result = mvc.post().uri("/phonebook/upload").multipart().exchange();

        assertThat(result).hasStatus3xxRedirection().hasRedirectedUrl("/phonebook");
        assertThat(result).flash().containsKey("globalMessage");
    }

    private void uploadExample() throws IOException {
        byte[] content = new ClassPathResource("phonebook-example.xlsx").getContentAsByteArray();
        assertThat(mvc.post().uri("/phonebook/upload").multipart()
            .file(new MockMultipartFile("excelFile", "phonebook-example.xlsx", null, content))
            .session(session)).hasStatus3xxRedirection().hasRedirectedUrl("/phonebook");
    }

    private void convert(String... mappings) {
        var request = mvc.post().uri("/phonebook/convert").session(session).param("phonebookName", "Familie")
            .param("ldapBaseDn", "ou=people,dc=test");
        for (int i = 0; i < mappings.length; i++) {
            request.param("columnMappings[" + i + "]", mappings[i]);
        }
        assertThat(request).hasStatus3xxRedirection().hasRedirectedUrl("/phonebook");
    }
}
