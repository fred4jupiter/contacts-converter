package de.fred4jupiter.contacts.converter.phonebook;

/**
 * Thrown if the columns are not mapped correctly. Carries the key of a translated message for the user.
 */
public class InvalidMappingException extends RuntimeException {

    private final String msgKey;

    public InvalidMappingException(String msgKey, String message) {
        super(message);
        this.msgKey = msgKey;
    }

    public String getMsgKey() {
        return msgKey;
    }
}
