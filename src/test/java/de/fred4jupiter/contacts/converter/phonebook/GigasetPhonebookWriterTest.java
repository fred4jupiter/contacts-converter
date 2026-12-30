package de.fred4jupiter.contacts.converter.phonebook;

import org.junit.jupiter.api.Test;

import java.nio.charset.StandardCharsets;
import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;

class GigasetPhonebookWriterTest {

    private final GigasetPhonebookWriter writer = new GigasetPhonebookWriter();

    @Test
    void writesGigasetFormat() {
        List<Contact> contacts = List.of(
            new Contact("Mustermann", "Max", List.of(new PhoneNumber(PhoneType.HOME, "030123"),
                new PhoneNumber(PhoneType.MOBILE, "01711234567"), new PhoneNumber(PhoneType.WORK, "02261123456"))),
            new Contact("Musterfrau, Anna", "", List.of(new PhoneNumber(PhoneType.WORK, "02762123456"))),
            new Contact("Müller & \u0001\"Söhne\"", "", List.of(new PhoneNumber(PhoneType.HOME, "030456"))));

        String xml = new String(writer.write(contacts), StandardCharsets.UTF_8);

        assertThat(xml).isEqualTo("""
            <?xml version="1.0" encoding="UTF-8"?>
            <!DOCTYPE LocalDirectory>
            <list>
                <entry surname="Mustermann" name="Max" office1="02261123456" office2="" mobile1="01711234567" mobile2="" home1="030123" home2=""/>
                <entry surname="Musterfrau" name="Anna" office1="02762123456" office2="" mobile1="" mobile2="" home1="" home2=""/>
                <entry surname="Müller &amp; &quot;Söhne&quot;" name="" office1="" office2="" mobile1="" mobile2="" home1="030456" home2=""/>
            </list>""");
    }
}
