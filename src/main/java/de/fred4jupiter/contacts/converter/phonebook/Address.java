package de.fred4jupiter.contacts.converter.phonebook;

import java.io.Serializable;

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
}
