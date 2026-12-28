package de.fred4jupiter.contacts.converter.excel;

import java.io.Serializable;
import java.util.ArrayList;
import java.util.List;

/**
 * The content of an uploaded Excel sheet: the header row and all data rows that are not blank.
 */
public record ExcelTable(String sheetName, List<ExcelColumn> columns, List<ExcelRow> rows) implements Serializable {

    public ExcelTable {
        columns = new ArrayList<>(columns);
        rows = new ArrayList<>(rows);
    }

    public int columnCount() {
        return columns.size();
    }

    public int rowCount() {
        return rows.size();
    }

    /**
     * The first rows of the table, e.g. for a preview.
     */
    public List<ExcelRow> firstRows(int maxRows) {
        return rows.subList(0, Math.min(maxRows, rows.size()));
    }

    public boolean hasValues(int columnIndex) {
        return rows.stream().anyMatch(row -> !row.values().get(columnIndex).isEmpty());
    }
}
