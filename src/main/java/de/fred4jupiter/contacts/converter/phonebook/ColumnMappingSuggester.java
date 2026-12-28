package de.fred4jupiter.contacts.converter.phonebook;

import de.fred4jupiter.contacts.converter.excel.ExcelColumn;
import de.fred4jupiter.contacts.converter.excel.ExcelTable;
import org.springframework.stereotype.Component;

import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Locale;

/**
 * Suggests the contact field of each column based on the column headers.
 */
@Component
public class ColumnMappingSuggester {

    /**
     * @return the suggested field of each column, null for a column that should not be imported
     */
    public List<ContactField> suggestMapping(ExcelTable table) {
        List<ContactField> mappings = new ArrayList<>(Collections.nCopies(table.columnCount(), null));
        for (int i = 0; i < table.columnCount(); i++) {
            ContactField field = findField(table.columns().get(i));
            if (field != null && !mappings.contains(field)) {
                mappings.set(i, field);
            }
        }
        splitAreaCodes(table, mappings);
        return mappings;
    }

    private ContactField findField(ExcelColumn column) {
        String normalizedHeader = column.header().toLowerCase(Locale.ROOT).replaceAll("[^\\p{L}\\p{N}]", "");
        for (ContactField field : ContactField.values()) {
            if (field.matchesHeader(normalizedHeader)) {
                return field;
            }
        }
        return null;
    }

    /**
     * A phone column followed by a filled column without header contains the area code, the number is in the next column.
     */
    private void splitAreaCodes(ExcelTable table, List<ContactField> mappings) {
        for (PhoneType type : PhoneType.values()) {
            int index = mappings.indexOf(type.getNumberField());
            int next = index + 1;
            if (index >= 0 && next < table.columnCount() && !mappings.contains(type.getAreaCodeField())
                && !table.columns().get(next).hasHeader() && table.hasValues(next)) {
                mappings.set(index, type.getAreaCodeField());
                mappings.set(next, type.getNumberField());
            }
        }
    }
}
