package de.fred4jupiter.contacts.converter.phonebook;

final class XmlText {

    // control characters are not allowed in XML 1.0, not even escaped
    private static final String INVALID_XML_CHARS = "[^\\t\\n\\r\\x{20}-\\x{D7FF}\\x{E000}-\\x{FFFD}\\x{10000}-\\x{10FFFF}]";

    private XmlText() {
    }

    static String clean(String text) {
        return text.replaceAll(INVALID_XML_CHARS, "");
    }
}
