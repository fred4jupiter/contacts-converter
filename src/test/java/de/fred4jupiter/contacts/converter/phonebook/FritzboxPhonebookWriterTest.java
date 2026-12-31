package de.fred4jupiter.contacts.converter.phonebook;

import org.junit.jupiter.api.Test;

import java.nio.charset.StandardCharsets;
import java.time.Instant;
import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;

class FritzboxPhonebookWriterTest {

    private final FritzboxPhonebookWriter writer = new FritzboxPhonebookWriter();

    @Test
    void writesFritzboxFormat() {
        Contact contact = new Contact("Müller & \u0001Söhne", "",
            List.of(new PhoneNumber(PhoneType.HOME, "024567563"), new PhoneNumber(PhoneType.MOBILE, "0162348978")),
            new Address("Hauptstr. 1", "12345", "Berlin"), "info@example.com");

        String xml = new String(writer.write("Telefonbuch", List.of(contact), Instant.ofEpochSecond(1452942284)), StandardCharsets.UTF_8);

        assertThat(xml).isEqualToIgnoringWhitespace("""
            <?xml version="1.0" encoding="UTF-8"?>
            <phonebooks>
                <phonebook name="Telefonbuch">
                    <contact>
                        <category>0</category>
                        <person>
                            <realName>Müller &amp; Söhne</realName>
                        </person>
                        <telephony nid="2">
                            <number id="0" prio="1" type="home">024567563</number>
                            <number id="1" prio="0" type="mobile">0162348978</number>
                        </telephony>
                        <services nid="1">
                            <email classifier="private" id="0">info@example.com</email>
                        </services>
                        <setup/>
                        <mod_time>1452942284</mod_time>
                        <uniqueid>1</uniqueid>
                    </contact>
                </phonebook>
            </phonebooks>
            """);
    }
}
