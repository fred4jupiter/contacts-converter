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
 * @param email     empty if it is not known
 */
public record Contact(String lastName, String firstName, List<PhoneNumber> phoneNumbers, Address address, String email) implements Serializable {

    public Contact {
        phoneNumbers = new ArrayList<>(phoneNumbers);
    }

    /**
     * A contact without address and email address.
     */
    public Contact(String lastName, String firstName, List<PhoneNumber> phoneNumbers) {
        this(lastName, firstName, phoneNumbers, Address.EMPTY, "");
    }

    /**
     * @return the full name in the format "last name, first name"
     */
    public String name() {
        return join(", ", lastName, firstName);
    }

    /**
     * @return the full name in the format "first name last name"
     */
    public String displayName() {
        return join(" ", firstName, lastName);
    }

    private static String join(String separator, String... names) {
        return Stream.of(names).filter(StringUtils::isNotEmpty).collect(Collectors.joining(separator));
    }
}
