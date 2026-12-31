package de.fred4jupiter.contacts.converter.phonebook;

import de.fred4jupiter.contacts.converter.excel.ExcelColumn;
import de.fred4jupiter.contacts.converter.excel.ExcelTable;
import org.springframework.stereotype.Component;

import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Locale;

/**
 * Suggests the contact field of each column based on the column headers and values.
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
        suggestCombinedName(table, mappings);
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
     * A name column contains both names if there is no column for the first name and most values contain a comma. A
     * combined column replaces separate name columns, because they cannot be used together.
     */
    private void suggestCombinedName(ExcelTable table, List<ContactField> mappings) {
        int nameIndex = mappings.indexOf(ContactField.NAME);
        if (nameIndex >= 0 && !mappings.contains(ContactField.FIRST_NAME) && !mappings.contains(ContactField.LAST_AND_FIRST_NAME)
            && mostValuesContainComma(table, nameIndex)) {
            mappings.set(nameIndex, ContactField.LAST_AND_FIRST_NAME);
        }
        if (mappings.contains(ContactField.LAST_AND_FIRST_NAME)) {
            mappings.replaceAll(field -> field == ContactField.NAME || field == ContactField.FIRST_NAME ? null : field);
        }
    }

    private boolean mostValuesContainComma(ExcelTable table, int columnIndex) {
        List<String> values = table.rows().stream()
            .map(row -> row.values().get(columnIndex))
            .filter(value -> !value.isEmpty())
            .toList();
        long withComma = values.stream().filter(value -> value.contains(",")).count();
        return withComma * 2 > values.size();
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
