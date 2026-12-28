package de.fred4jupiter.contacts.converter.phonebook;

import java.io.Serializable;

public record PhoneNumber(PhoneType type, String number) implements Serializable {
}
