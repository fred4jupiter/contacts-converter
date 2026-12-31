package de.fred4jupiter.contacts.converter.phonebook;

import org.springframework.stereotype.Component;

import javax.naming.InvalidNameException;
import javax.naming.ldap.LdapName;
import java.text.Normalizer;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;
import java.util.regex.Pattern;

/**
 * Writes contacts as LDIF file for an OpenLDAP server. Only attributes of the standard schema (inetOrgPerson) are used. The
 * server rejects invalid entries, so values that are not allowed by the schema are omitted.
 */
@Component
public class OpenLdapWriter {

    // syntax of a phone number in LDAP, e.g. * and # are not allowed
    private static final Pattern PHONE_NUMBER = Pattern.compile("\\+?[0-9]+");

    // the syntax of the mail attribute allows only ASCII characters
    private static final Pattern EMAIL = Pattern.compile("\\p{ASCII}+");

    /**
     * @return true if the text is a distinguished name that can be used as parent of the contacts
     */
    public static boolean isValidBaseDn(String baseDn) {
        try {
            return !new LdapName(baseDn).isEmpty();
        } catch (InvalidNameException e) {
            return false;
        }
    }

    /**
     * @param baseDn distinguished name of the existing entry the contacts are added to
     */
    public byte[] write(List<Contact> contacts, String baseDn) {
        // without version, because the files created by OpenLDAP do not contain it either
        LdifBuilder ldif = new LdifBuilder();
        Set<String> usedNames = new HashSet<>();
        for (Contact contact : contacts) {
            appendContact(ldif, contact, baseDn, usedNames);
        }
        return ldif.toBytes();
    }

    private void appendContact(LdifBuilder ldif, Contact contact, String baseDn, Set<String> usedNames) {
        String displayName = PlainText.clean(contact.displayName());
        String uniqueName = toUniqueName(displayName, usedNames);
        String lastName = PlainText.clean(contact.lastName());

        ldif.entry("cn=" + LdifBuilder.escapeDn(uniqueName) + "," + baseDn, "top", "person", "organizationalPerson", "inetOrgPerson")
            .attribute("cn", uniqueName);
        if (!uniqueName.equals(displayName)) {
            ldif.attribute("cn", displayName);
        }
        // the last name is required
        ldif.attribute("sn", lastName.isEmpty() ? displayName : lastName)
            .attribute("givenName", PlainText.clean(contact.firstName()))
            .attribute("displayName", displayName);
        if (EMAIL.matcher(contact.email()).matches()) {
            ldif.attribute("mail", PlainText.clean(contact.email()));
        }
        for (PhoneNumber phoneNumber : contact.phoneNumbers()) {
            if (PHONE_NUMBER.matcher(phoneNumber.number()).matches()) {
                ldif.attribute(phoneNumber.type().getLdapAttribute(), phoneNumber.number());
            }
        }
        ldif.attribute("street", PlainText.clean(contact.address().street()))
            .attribute("postalCode", PlainText.clean(contact.address().postalCode()))
            .attribute("l", PlainText.clean(contact.address().city()));
    }

    /**
     * Appends a number if the name was already used, because the distinguished names must be unique (ignoring the case).
     */
    private String toUniqueName(String name, Set<String> usedNames) {
        String uniqueName = name;
        for (int i = 2; !usedNames.add(Normalizer.normalize(uniqueName, Normalizer.Form.NFKC).toLowerCase(Locale.ROOT)); i++) {
            uniqueName = name + " " + i;
        }
        return uniqueName;
    }
}
