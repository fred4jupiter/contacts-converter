package de.fred4jupiter.contacts.converter.phonebook;

import org.apache.commons.lang3.StringUtils;

final class PlainText {

    private PlainText() {
    }

    /**
     * Replaces line breaks by spaces and removes other control characters.
     */
    static String clean(String text) {
        return StringUtils.normalizeSpace(text.replaceAll("[\\p{Cntrl}&&[^\\s]]", ""));
    }
}
