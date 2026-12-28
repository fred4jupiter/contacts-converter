package de.fred4jupiter.contacts.converter.excel;

import java.io.Serializable;
import java.util.ArrayList;
import java.util.List;

/**
 * @param rowNumber row number as shown in Excel (starting with 1)
 * @param values    cell values, one for each column of the table
 */
public record ExcelRow(int rowNumber, List<String> values) implements Serializable {

    public ExcelRow {
        // copy into a serializable list, because the table is kept in the HTTP session
        values = new ArrayList<>(values);
    }
}
