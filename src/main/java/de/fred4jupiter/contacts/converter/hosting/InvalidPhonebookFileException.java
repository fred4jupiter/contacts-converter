package de.fred4jupiter.contacts.converter.hosting;

/**
 * Thrown if an uploaded file is not a phone book XML file.
 */
public class InvalidPhonebookFileException extends RuntimeException {

    public InvalidPhonebookFileException(String message) {
        super(message);
    }

    public InvalidPhonebookFileException(String message, Throwable cause) {
        super(message, cause);
    }
}
