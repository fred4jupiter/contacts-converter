package de.fred4jupiter.contacts.converter.phonebook;

import java.nio.charset.StandardCharsets;
import java.util.Base64;
import java.util.regex.Pattern;

/**
 * Creates the content of an LDIF file (RFC 2849).
 */
final class LdifBuilder {

    private static final String LINE_BREAK = "\n";

    // maximum length of a line without the line break, longer lines are folded
    private static final int MAX_LINE_LENGTH = 76;

    // other values must be Base64 encoded, e.g. values with umlauts
    private static final Pattern SAFE_VALUE = Pattern.compile("[\\x21-\\x7E&&[^:<]]([\\x20-\\x7E]*[\\x21-\\x7E])?");

    private final StringBuilder out = new StringBuilder();

    /**
     * Escapes special characters of a value in a distinguished name (RFC 4514).
     */
    static String escapeDn(String value) {
        String escaped = value.replaceAll("[\\\\,+\"<>;=]", "\\\\$0");
        return escaped.startsWith("#") ? "\\" + escaped : escaped;
    }

    LdifBuilder version() {
        appendLine("version: 1");
        return this;
    }

    /**
     * Starts a new entry, entries are separated by an empty line.
     */
    LdifBuilder entry(String dn, String... objectClasses) {
        if (out.indexOf("dn:") >= 0) {
            out.append(LINE_BREAK);
        }
        attribute("dn", dn);
        for (String objectClass : objectClasses) {
            attribute("objectClass", objectClass);
        }
        return this;
    }

    /**
     * Empty attributes are omitted.
     */
    LdifBuilder attribute(String name, String value) {
        if (value.isEmpty()) {
            return this;
        }
        if (SAFE_VALUE.matcher(value).matches()) {
            appendLine(name + ": " + value);
        } else {
            appendLine(name + ":: " + Base64.getEncoder().encodeToString(value.getBytes(StandardCharsets.UTF_8)));
        }
        return this;
    }

    byte[] toBytes() {
        return out.toString().getBytes(StandardCharsets.US_ASCII);
    }

    /**
     * Folds long lines: a continuation line starts with a space. The line contains only ASCII characters.
     */
    private void appendLine(String line) {
        int end = Math.min(MAX_LINE_LENGTH, line.length());
        out.append(line, 0, end).append(LINE_BREAK);
        while (end < line.length()) {
            int start = end;
            end = Math.min(start + MAX_LINE_LENGTH - 1, line.length());
            out.append(' ').append(line, start, end).append(LINE_BREAK);
        }
    }
}
