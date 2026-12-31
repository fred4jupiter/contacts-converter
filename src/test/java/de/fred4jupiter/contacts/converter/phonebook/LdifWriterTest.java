package de.fred4jupiter.contacts.converter.phonebook;

import org.junit.jupiter.api.Test;

import java.nio.charset.StandardCharsets;
import java.util.Base64;
import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;

class LdifWriterTest {

    private final LdifWriter writer = new LdifWriter();

    @Test
    void writesLdif() {
        String ldif = write(
            new Contact("Mustermann", "Max", List.of(new PhoneNumber(PhoneType.HOME, "030123"),
                new PhoneNumber(PhoneType.MOBILE, "+491711234567"), new PhoneNumber(PhoneType.WORK, "02261123456")),
                new Address("Hauptstr. 1", "01234", "Berlin"), "max@example.com"),
            new Contact("Company, Inc.", "", List.of(new PhoneNumber(PhoneType.WORK, "02762123456"))));

        assertThat(ldif).isEqualTo("""
            version: 1
            dn: cn=Max Mustermann,mail=max@example.com
            objectClass: top
            objectClass: person
            objectClass: organizationalPerson
            objectClass: inetOrgPerson
            objectClass: mozillaAbPersonAlpha
            cn: Max Mustermann
            sn: Mustermann
            givenName: Max
            mail: max@example.com
            homePhone: 030123
            mobile: +491711234567
            telephoneNumber: 02261123456
            mozillaHomeStreet: Hauptstr. 1
            mozillaHomePostalCode: 01234
            mozillaHomeLocalityName: Berlin

            dn: cn=Company\\, Inc.
            objectClass: top
            objectClass: person
            objectClass: organizationalPerson
            objectClass: inetOrgPerson
            objectClass: mozillaAbPersonAlpha
            cn: Company, Inc.
            sn: Company, Inc.
            telephoneNumber: 02762123456
            """);
    }

    @Test
    void encodesUnsafeValues() {
        String ldif = write(new Contact("Müller", "", List.of(), new Address(":1", "", "<x"), ""));

        assertThat(ldif).contains("\ndn:: " + base64("cn=Müller") + "\n", "\nsn:: " + base64("Müller") + "\n",
            "\nmozillaHomeStreet:: " + base64(":1") + "\n", "\nmozillaHomeLocalityName:: " + base64("<x") + "\n");
    }

    @Test
    void foldsLongLines() {
        String name = "ü".repeat(100);

        String ldif = write(new Contact(name, "", List.of()));

        assertThat(ldif.lines()).allSatisfy(line -> assertThat(line).hasSizeLessThanOrEqualTo(76));
        assertThat(ldif.replace("\n ", "")).contains("\nsn:: " + base64(name) + "\n");
    }

    private String base64(String value) {
        return Base64.getEncoder().encodeToString(value.getBytes(StandardCharsets.UTF_8));
    }

    private String write(Contact... contacts) {
        return new String(writer.write(List.of(contacts)), StandardCharsets.UTF_8);
    }
}
