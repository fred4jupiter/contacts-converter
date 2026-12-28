package de.fred4jupiter.contacts.converter.excel;

/**
 * Thrown if an uploaded Excel file cannot be read. Carries the key of a translated message for the user.
 */
public class ExcelImportException extends RuntimeException {

    private final String msgKey;

    public ExcelImportException(String msgKey, String message) {
        this(msgKey, message, null);
    }

    public ExcelImportException(String msgKey, String message, Throwable cause) {
        super(message, cause);
        this.msgKey = msgKey;
    }

    public String getMsgKey() {
        return msgKey;
    }
}
