package de.fred4jupiter.contacts.converter.phonebook;

import org.apache.commons.lang3.StringUtils;
import org.springframework.stereotype.Component;

import java.nio.charset.StandardCharsets;
import java.util.List;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * Writes contacts as vCards (RFC 2426). Version 3.0 is used because it is supported by more address books than 4.0.
 */
@Component
public class VcardWriter {

    private static final String LINE_BREAK = "\r\n";

    // maximum length of a line without the line break, longer lines are folded
    private static final int MAX_LINE_BYTES = 75;

    public byte[] write(List<Contact> contacts) {
        StringBuilder out = new StringBuilder();
        for (Contact contact : contacts) {
            appendContact(out, contact);
        }
        return out.toString().getBytes(StandardCharsets.UTF_8);
    }

    private void appendContact(StringBuilder out, Contact contact) {
        String lastName = PlainText.clean(contact.lastName());
        String firstName = PlainText.clean(contact.firstName());
        String displayName = Stream.of(firstName, lastName)
            .filter(StringUtils::isNotEmpty)
            .collect(Collectors.joining(" "));

        appendLine(out, "BEGIN:VCARD");
        appendLine(out, "VERSION:3.0");
        // last name, first name, additional names, prefixes and suffixes
        appendLine(out, "N:" + escape(lastName) + ";" + escape(firstName) + ";;;");
        appendLine(out, "FN:" + escape(displayName));
        for (PhoneNumber phoneNumber : contact.phoneNumbers()) {
            appendLine(out, "TEL;TYPE=" + toVcardType(phoneNumber.type()) + ":" + phoneNumber.number());
        }
        if (!contact.email().isEmpty()) {
            appendLine(out, "EMAIL;TYPE=INTERNET:" + escape(PlainText.clean(contact.email())));
        }
        Address address = contact.address();
        if (!address.isEmpty()) {
            // post office box, extended address, street, city, region, postal code and country
            appendLine(out, "ADR;TYPE=HOME:;;" + escape(PlainText.clean(address.street())) + ";" + escape(PlainText.clean(address.city()))
                + ";;" + escape(PlainText.clean(address.postalCode())) + ";");
        }
        appendLine(out, "END:VCARD");
    }

    private String toVcardType(PhoneType type) {
        return switch (type) {
            case HOME -> "HOME,VOICE";
            case MOBILE -> "CELL";
            case WORK -> "WORK,VOICE";
        };
    }

    private String escape(String text) {
        return text.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,");
    }

    /**
     * Folds long lines: a continuation line starts with a space. Characters are not split.
     */
    private void appendLine(StringBuilder out, String line) {
        int lineBytes = 0;
        for (int codePoint : line.codePoints().toArray()) {
            String character = Character.toString(codePoint);
            int bytes = character.getBytes(StandardCharsets.UTF_8).length;
            if (lineBytes + bytes > MAX_LINE_BYTES) {
                out.append(LINE_BREAK).append(' ');
                lineBytes = 1;
            }
            out.append(character);
            lineBytes += bytes;
        }
        out.append(LINE_BREAK);
    }
}
