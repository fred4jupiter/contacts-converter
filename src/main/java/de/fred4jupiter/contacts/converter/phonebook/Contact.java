package de.fred4jupiter.contacts.converter.phonebook;

import org.apache.commons.lang3.StringUtils;

import java.io.Serializable;
import java.util.ArrayList;
import java.util.List;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * @param lastName  value of the name column, contains the full name if the sheet has no separate column for the first name
 * @param firstName empty if the sheet has no separate column for the first name
 */
public record Contact(String lastName, String firstName, List<PhoneNumber> phoneNumbers) implements Serializable {

    public Contact {
        phoneNumbers = new ArrayList<>(phoneNumbers);
    }

    /**
     * @return the full name in the format "last name, first name"
     */
    public String name() {
        return Stream.of(lastName, firstName)
            .filter(StringUtils::isNotEmpty)
            .collect(Collectors.joining(", "));
    }

    /**
     * @return the last name without the first name, even if a single name column contains "last name, first name"
     */
    public String surname() {
        return firstName.isEmpty() ? StringUtils.substringBefore(lastName, ",").trim() : lastName;
    }

    /**
     * @return the first name, taken from a single name column if it contains "last name, first name"
     */
    public String givenName() {
        return firstName.isEmpty() ? StringUtils.substringAfter(lastName, ",").trim() : firstName;
    }
}
