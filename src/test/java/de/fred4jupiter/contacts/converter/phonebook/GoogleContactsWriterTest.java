package de.fred4jupiter.contacts.converter.phonebook;

import org.junit.jupiter.api.Test;

import java.nio.charset.StandardCharsets;
import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;

class GoogleContactsWriterTest {

    private final GoogleContactsWriter writer = new GoogleContactsWriter();

    @Test
    void writesGoogleContactsFormat() {
        List<Contact> contacts = List.of(
            new Contact("Mustermann", "Max", List.of(new PhoneNumber(PhoneType.HOME, "030123"),
                new PhoneNumber(PhoneType.MOBILE, "+491711234567"), new PhoneNumber(PhoneType.WORK, "02261123456"))),
            new Contact("Musterfrau", "Anna", List.of(new PhoneNumber(PhoneType.WORK, "02762123456"))),
            new Contact("Müller\n\u0001\"Söhne\"", "A, B", List.of(new PhoneNumber(PhoneType.HOME, "030456"))));

        String csv = new String(writer.write(contacts), StandardCharsets.UTF_8);

        assertThat(csv).isEqualTo("""
            First Name,Last Name,Phone 1 - Label,Phone 1 - Value,Phone 2 - Label,Phone 2 - Value,Phone 3 - Label,Phone 3 - Value
            Max,Mustermann,Home,030123,Mobile,+491711234567,Work,02261123456
            Anna,Musterfrau,Work,02762123456,,,,
            "A, B","Müller ""Söhne\""",Home,030456,,,,
            """.replace("\n", "\r\n"));
    }
}
