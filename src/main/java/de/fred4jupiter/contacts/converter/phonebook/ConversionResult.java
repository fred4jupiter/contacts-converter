package de.fred4jupiter.contacts.converter.phonebook;

import java.io.Serializable;
import java.util.ArrayList;
import java.util.List;

public record ConversionResult(List<Contact> contacts, List<ConversionWarning> warnings) implements Serializable {

    public ConversionResult {
        contacts = new ArrayList<>(contacts);
        warnings = new ArrayList<>(warnings);
    }
}
