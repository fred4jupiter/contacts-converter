package de.fred4jupiter.contacts.converter.phonebook;

import java.io.Serializable;

/**
 * Data of the Excel sheet that could not be converted.
 *
 * @param rowNumber row number in the Excel sheet
 * @param msgKey    key of the translated message
 * @param value     the affected value
 */
public record ConversionWarning(int rowNumber, String msgKey, String value) implements Serializable {
}
