package de.fred4jupiter.contacts.converter.phonebook;

import org.junit.jupiter.api.Test;

import java.nio.charset.StandardCharsets;
import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;

class OpenLdapWriterTest {

    private static final String BASE_DN = "ou=contacts,dc=example,dc=com";

    private final OpenLdapWriter writer = new OpenLdapWriter();

    @Test
    void writesStandardAttributesBelowBaseDn() {
        String ldif = write(
            new Contact("Mustermann", "Max", List.of(new PhoneNumber(PhoneType.HOME, "030123"),
                new PhoneNumber(PhoneType.MOBILE, "+491711234567"), new PhoneNumber(PhoneType.WORK, "02261123456")),
                new Address("Hauptstr. 1", "01234", "Berlin"), "max@example.com"),
            new Contact("Company, Inc.", "", List.of(new PhoneNumber(PhoneType.WORK, "02762123456"))));

        assertThat(ldif).isEqualTo("""
            dn: cn=Max Mustermann,ou=contacts,dc=example,dc=com
            objectClass: top
            objectClass: person
            objectClass: organizationalPerson
            objectClass: inetOrgPerson
            cn: Max Mustermann
            sn: Mustermann
            givenName: Max
            displayName: Max Mustermann
            mail: max@example.com
            homePhone: 030123
            mobile: +491711234567
            telephoneNumber: 02261123456
            street: Hauptstr. 1
            postalCode: 01234
            l: Berlin

            dn: cn=Company\\, Inc.,ou=contacts,dc=example,dc=com
            objectClass: top
            objectClass: person
            objectClass: organizationalPerson
            objectClass: inetOrgPerson
            cn: Company, Inc.
            sn: Company, Inc.
            displayName: Company, Inc.
            telephoneNumber: 02762123456
            """);
    }

    @Test
    void createsUniqueNames() {
        String ldif = write(new Contact("A", "", List.of()), new Contact("a", "", List.of()), new Contact("A", "", List.of()));

        assertThat(ldif).contains("dn: cn=A," + BASE_DN, "dn: cn=a 2," + BASE_DN, "\ncn: a 2\ncn: a\n", "dn: cn=A 3," + BASE_DN);
    }

    @Test
    void writesOnlyValidEntries() {
        String ldif = write(new Contact("", "Max", List.of(new PhoneNumber(PhoneType.HOME, "**610"), new PhoneNumber(PhoneType.MOBILE, "0171")),
            Address.EMPTY, "max@müller.de"));

        assertThat(ldif).contains("\nsn: Max\n", "\nmobile: 0171\n").doesNotContain("homePhone", "mail");
    }

    @Test
    void validatesBaseDn() {
        assertThat(OpenLdapWriter.isValidBaseDn(BASE_DN)).isTrue();
        assertThat(OpenLdapWriter.isValidBaseDn("contacts")).isFalse();
        assertThat(OpenLdapWriter.isValidBaseDn("")).isFalse();
    }

    private String write(Contact... contacts) {
        return new String(writer.write(List.of(contacts), BASE_DN), StandardCharsets.UTF_8);
    }
}
