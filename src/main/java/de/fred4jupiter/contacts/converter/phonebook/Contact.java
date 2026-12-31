package de.fred4jupiter.contacts.converter.phonebook;

import org.apache.commons.lang3.StringUtils;

import java.io.Serializable;
import java.util.ArrayList;
import java.util.List;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * @param lastName  contains the full name if the first name is not known separately
 * @param firstName empty if it is not known separately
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
}
