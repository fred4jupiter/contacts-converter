package de.fred4jupiter.contacts.converter.phonebook;

import org.apache.commons.lang3.StringUtils;

import java.io.Serializable;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * The postal address of a contact, unknown parts are empty.
 *
 * @param street street with house number
 */
public record Address(String street, String postalCode, String city) implements Serializable {

    static final Address EMPTY = new Address("", "", "");

    public boolean isEmpty() {
        return street.isEmpty() && postalCode.isEmpty() && city.isEmpty();
    }

    /**
     * @return the address in one line, e.g. "Hauptstr. 1, 12345 Berlin"
     */
    public String singleLine() {
        return join(", ", street, join(" ", postalCode, city));
    }

    private static String join(String separator, String... parts) {
        return Stream.of(parts).filter(StringUtils::isNotEmpty).collect(Collectors.joining(separator));
    }
}
