package de.fred4jupiter.contacts.converter.phonebook;

import org.junit.jupiter.api.Test;

import java.nio.charset.StandardCharsets;
import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;

class VcardWriterTest {

    private final VcardWriter writer = new VcardWriter();

    @Test
    void writesVcards() {
        String vcards = write(
            new Contact("Mustermann", "Max", List.of(new PhoneNumber(PhoneType.HOME, "030123"),
                new PhoneNumber(PhoneType.MOBILE, "+491711234567"), new PhoneNumber(PhoneType.WORK, "02261123456"))),
            new Contact("Musterfrau", "Anna", List.of(new PhoneNumber(PhoneType.WORK, "02762123456"))));

        assertThat(vcards).isEqualTo("""
            BEGIN:VCARD
            VERSION:3.0
            N:Mustermann;Max;;;
            FN:Max Mustermann
            TEL;TYPE=HOME,VOICE:030123
            TEL;TYPE=CELL:+491711234567
            TEL;TYPE=WORK,VOICE:02261123456
            END:VCARD
            BEGIN:VCARD
            VERSION:3.0
            N:Musterfrau;Anna;;;
            FN:Anna Musterfrau
            TEL;TYPE=WORK,VOICE:02762123456
            END:VCARD
            """.replace("\n", "\r\n"));
    }

    @Test
    void writesAddressAndEmail() {
        String vcards = write(new Contact("A", "", List.of(), new Address("Hauptstr. 1; Hof", "12345", "Berlin"), "a@example.com"),
            new Contact("B", "", List.of(), new Address("", "", "Köln"), ""));

        assertThat(vcards).contains("\r\nEMAIL;TYPE=INTERNET:a@example.com\r\nADR;TYPE=HOME:;;Hauptstr. 1\\; Hof;Berlin;;12345;\r\nEND:VCARD",
            "\r\nFN:B\r\nADR;TYPE=HOME:;;;Köln;;;\r\nEND:VCARD");
    }

    @Test
    void escapesSpecialCharactersAndRemovesControlCharacters() {
        String vcards = write(new Contact("Müller; Söhne\\Co\nKG\u0001", "A, B", List.of()));

        assertThat(vcards).contains("\r\nN:Müller\\; Söhne\\\\Co KG;A\\, B;;;\r\n",
            "\r\nFN:A\\, B Müller\\; Söhne\\\\Co KG\r\n");
    }

    @Test
    void foldsLongLinesWithoutSplittingCharacters() {
        String name = "ü".repeat(100);

        String vcards = write(new Contact(name, "", List.of()));

        assertThat(vcards.split("\r\n")).allSatisfy(line ->
            assertThat(line.getBytes(StandardCharsets.UTF_8)).hasSizeLessThanOrEqualTo(75));
        assertThat(vcards.replace("\r\n ", "")).contains("\r\nFN:" + name + "\r\n");
    }

    private String write(Contact... contacts) {
        return new String(writer.write(List.of(contacts)), StandardCharsets.UTF_8);
    }
}
