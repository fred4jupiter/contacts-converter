package de.fred4jupiter.contacts.converter.phonebook;

import org.springframework.stereotype.Component;

import java.nio.charset.StandardCharsets;
import java.util.Base64;
import java.util.List;
import java.util.regex.Pattern;

/**
 * Writes contacts in the LDIF format (RFC 2849) with the attributes of the Thunderbird address book: the standard LDAP
 * attributes have no separate fields for a private address.
 */
@Component
public class LdifWriter {

    private static final String LINE_BREAK = "\n";

    // maximum length of a line without the line break, longer lines are folded
    private static final int MAX_LINE_LENGTH = 76;

    // other values must be Base64 encoded, e.g. values with umlauts
    private static final Pattern SAFE_VALUE = Pattern.compile("[\\x21-\\x7E&&[^:<]]([\\x20-\\x7E]*[\\x21-\\x7E])?");

    public byte[] write(List<Contact> contacts) {
        StringBuilder out = new StringBuilder();
        appendLine(out, "version: 1");
        for (int i = 0; i < contacts.size(); i++) {
            if (i > 0) {
                out.append(LINE_BREAK);
            }
            appendContact(out, contacts.get(i));
        }
        return out.toString().getBytes(StandardCharsets.US_ASCII);
    }

    private void appendContact(StringBuilder out, Contact contact) {
        String displayName = PlainText.clean(contact.displayName());
        String email = PlainText.clean(contact.email());

        String dn = "cn=" + escapeDn(displayName);
        appendAttribute(out, "dn", email.isEmpty() ? dn : dn + ",mail=" + escapeDn(email));
        for (String objectClass : List.of("top", "person", "organizationalPerson", "inetOrgPerson", "mozillaAbPersonAlpha")) {
            appendAttribute(out, "objectClass", objectClass);
        }
        appendAttribute(out, "cn", displayName);
        appendAttribute(out, "sn", PlainText.clean(contact.lastName()));
        appendAttribute(out, "givenName", PlainText.clean(contact.firstName()));
        appendAttribute(out, "mail", email);
        for (PhoneNumber phoneNumber : contact.phoneNumbers()) {
            appendAttribute(out, toAttribute(phoneNumber.type()), phoneNumber.number());
        }
        appendAttribute(out, "mozillaHomeStreet", PlainText.clean(contact.address().street()));
        appendAttribute(out, "mozillaHomePostalCode", PlainText.clean(contact.address().postalCode()));
        appendAttribute(out, "mozillaHomeLocalityName", PlainText.clean(contact.address().city()));
    }

    private String toAttribute(PhoneType type) {
        return switch (type) {
            case HOME -> "homePhone";
            case MOBILE -> "mobile";
            // the phone number at work
            case WORK -> "telephoneNumber";
        };
    }

    /**
     * Escapes special characters of a value in a distinguished name (RFC 4514).
     */
    private String escapeDn(String value) {
        String escaped = value.replaceAll("[\\\\,+\"<>;=]", "\\\\$0");
        return escaped.startsWith("#") ? "\\" + escaped : escaped;
    }

    /**
     * Empty attributes are omitted.
     */
    private void appendAttribute(StringBuilder out, String name, String value) {
        if (value.isEmpty()) {
            return;
        }
        if (SAFE_VALUE.matcher(value).matches()) {
            appendLine(out, name + ": " + value);
        } else {
            appendLine(out, name + ":: " + Base64.getEncoder().encodeToString(value.getBytes(StandardCharsets.UTF_8)));
        }
    }

    /**
     * Folds long lines: a continuation line starts with a space. The line contains only ASCII characters.
     */
    private void appendLine(StringBuilder out, String line) {
        int end = Math.min(MAX_LINE_LENGTH, line.length());
        out.append(line, 0, end).append(LINE_BREAK);
        while (end < line.length()) {
            int start = end;
            end = Math.min(start + MAX_LINE_LENGTH - 1, line.length());
            out.append(' ').append(line, start, end).append(LINE_BREAK);
        }
    }
}
