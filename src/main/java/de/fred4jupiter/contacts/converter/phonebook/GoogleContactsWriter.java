package de.fred4jupiter.contacts.converter.phonebook;

import org.springframework.stereotype.Component;

import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.List;
import java.util.stream.Collectors;

/**
 * Writes contacts in the CSV format of Google Contacts. Google assigns the columns by their headers, so only the used
 * columns are written.
 */
@Component
public class GoogleContactsWriter {

    private static final String LINE_BREAK = "\r\n";

    // a contact has at most one number of each type
    private static final int MAX_PHONE_NUMBERS = PhoneType.values().length;

    public byte[] write(List<Contact> contacts) {
        StringBuilder out = new StringBuilder();
        appendLine(out, headers());
        for (Contact contact : contacts) {
            appendLine(out, toValues(contact));
        }
        return out.toString().getBytes(StandardCharsets.UTF_8);
    }

    private List<String> headers() {
        List<String> headers = new ArrayList<>(List.of("First Name", "Last Name", "E-mail 1 - Label", "E-mail 1 - Value"));
        for (int i = 1; i <= MAX_PHONE_NUMBERS; i++) {
            headers.add("Phone " + i + " - Label");
            headers.add("Phone " + i + " - Value");
        }
        headers.addAll(List.of("Address 1 - Label", "Address 1 - Street", "Address 1 - City", "Address 1 - Postal Code"));
        return headers;
    }

    private List<String> toValues(Contact contact) {
        List<String> values = new ArrayList<>();
        values.add(PlainText.clean(contact.firstName()));
        values.add(PlainText.clean(contact.lastName()));
        values.add(contact.email().isEmpty() ? "" : "Home");
        values.add(PlainText.clean(contact.email()));
        for (int i = 0; i < MAX_PHONE_NUMBERS; i++) {
            boolean exists = i < contact.phoneNumbers().size();
            values.add(exists ? toLabel(contact.phoneNumbers().get(i).type()) : "");
            values.add(exists ? contact.phoneNumbers().get(i).number() : "");
        }
        Address address = contact.address();
        values.add(address.isEmpty() ? "" : "Home");
        values.add(PlainText.clean(address.street()));
        values.add(PlainText.clean(address.city()));
        values.add(PlainText.clean(address.postalCode()));
        return values;
    }

    private String toLabel(PhoneType type) {
        return switch (type) {
            case HOME -> "Home";
            case MOBILE -> "Mobile";
            case WORK -> "Work";
        };
    }

    private void appendLine(StringBuilder out, List<String> values) {
        out.append(values.stream().map(this::escape).collect(Collectors.joining(","))).append(LINE_BREAK);
    }

    private String escape(String value) {
        if (value.contains(",") || value.contains("\"")) {
            return "\"" + value.replace("\"", "\"\"") + "\"";
        }
        return value;
    }
}
