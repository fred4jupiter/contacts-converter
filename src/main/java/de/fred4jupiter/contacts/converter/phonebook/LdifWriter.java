package de.fred4jupiter.contacts.converter.phonebook;

import org.springframework.stereotype.Component;

import java.util.List;

/**
 * Writes contacts in the LDIF format with the attributes of the Thunderbird address book: the standard LDAP attributes
 * have no separate fields for a private address.
 */
@Component
public class LdifWriter {

    public byte[] write(List<Contact> contacts) {
        LdifBuilder ldif = new LdifBuilder().version();
        for (Contact contact : contacts) {
            appendContact(ldif, contact);
        }
        return ldif.toBytes();
    }

    private void appendContact(LdifBuilder ldif, Contact contact) {
        String displayName = PlainText.clean(contact.displayName());
        String email = PlainText.clean(contact.email());

        String dn = "cn=" + LdifBuilder.escapeDn(displayName);
        ldif.entry(email.isEmpty() ? dn : dn + ",mail=" + LdifBuilder.escapeDn(email),
                "top", "person", "organizationalPerson", "inetOrgPerson", "mozillaAbPersonAlpha")
            .attribute("cn", displayName)
            .attribute("sn", PlainText.clean(contact.lastName()))
            .attribute("givenName", PlainText.clean(contact.firstName()))
            .attribute("mail", email);
        for (PhoneNumber phoneNumber : contact.phoneNumbers()) {
            ldif.attribute(phoneNumber.type().getLdapAttribute(), phoneNumber.number());
        }
        ldif.attribute("mozillaHomeStreet", PlainText.clean(contact.address().street()))
            .attribute("mozillaHomePostalCode", PlainText.clean(contact.address().postalCode()))
            .attribute("mozillaHomeLocalityName", PlainText.clean(contact.address().city()));
    }
}
