package de.fred4jupiter.contacts.converter.excel;

import java.io.Serializable;

/**
 * @param letter column letter as shown in Excel, e.g. "F"
 * @param header text of the header row, empty if the column has no header
 */
public record ExcelColumn(String letter, String header) implements Serializable {

    public boolean hasHeader() {
        return !header.isEmpty();
    }
}
