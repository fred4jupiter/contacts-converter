package de.fred4jupiter.contacts.converter.web;

import de.fred4jupiter.contacts.converter.config.LocaleConfig;
import jakarta.servlet.http.Cookie;
import org.junit.jupiter.api.Test;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.boot.test.context.SpringBootTest;
import org.springframework.boot.webmvc.test.autoconfigure.AutoConfigureMockMvc;
import org.springframework.test.web.servlet.assertj.MockMvcTester;
import org.springframework.test.web.servlet.assertj.MvcTestResult;

import java.util.Locale;

import static org.assertj.core.api.Assertions.assertThat;

@SpringBootTest
@AutoConfigureMockMvc
class LocaleConfigTest {

    private static final String ENGLISH_TEXT = "Upload Excel file";

    private static final String GERMAN_TEXT = "Excel-Datei hochladen";

    @Autowired
    private MockMvcTester mvc;

    @Test
    void usesBrowserLanguageByDefault() {
        assertThat(mvc.get().uri("/phonebook").locale(Locale.GERMANY)).bodyText().contains("<html lang=\"de\"", GERMAN_TEXT);
        assertThat(mvc.get().uri("/phonebook").locale(Locale.FRENCH)).bodyText().contains("<html lang=\"en\"", ENGLISH_TEXT);
    }

    @Test
    void selectedLanguageOverridesBrowserLanguageAndIsKept() {
        MvcTestResult selected = mvc.get().uri("/phonebook?lang=de").locale(Locale.ENGLISH).exchange();
        assertThat(selected).hasStatusOk().bodyText().contains(GERMAN_TEXT);

        Cookie cookie = selected.getResponse().getCookie(LocaleConfig.COOKIE_NAME);
        assertThat(cookie).isNotNull();
        assertThat(mvc.get().uri("/hosting").locale(Locale.ENGLISH).cookie(cookie)).bodyText().contains("Telefonbuch bereitstellen");
        assertThat(mvc.get().uri("/phonebook?lang=en").locale(Locale.GERMAN).cookie(cookie)).bodyText().contains(ENGLISH_TEXT);
    }

    @Test
    void unsupportedLanguageFallsBackToBrowserLanguage() {
        assertThat(mvc.get().uri("/phonebook?lang=xx").locale(Locale.GERMAN)).hasStatusOk().bodyText().contains(GERMAN_TEXT);
        assertThat(mvc.get().uri("/phonebook").locale(Locale.GERMAN).cookie(new Cookie(LocaleConfig.COOKIE_NAME, "!!")))
            .hasStatusOk().bodyText().contains(GERMAN_TEXT);
    }
}
