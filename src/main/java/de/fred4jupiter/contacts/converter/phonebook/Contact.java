package de.fred4jupiter.contacts.converter.phonebook;

import java.io.Serializable;
import java.util.ArrayList;
import java.util.List;

public record Contact(String name, List<PhoneNumber> phoneNumbers) implements Serializable {

    public Contact {
        phoneNumbers = new ArrayList<>(phoneNumbers);
    }
}
