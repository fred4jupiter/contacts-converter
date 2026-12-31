package de.fred4jupiter.contacts.converter.phonebook;

import de.fred4jupiter.contacts.converter.excel.ExcelRow;
import de.fred4jupiter.contacts.converter.excel.ExcelTable;
import org.apache.commons.lang3.StringUtils;
import org.springframework.stereotype.Component;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.EnumMap;
import java.util.List;
import java.util.Map;
import java.util.regex.Pattern;

/**
 * Converts the rows of an Excel sheet to contacts using the column mapping. Values that cannot be converted are
 * reported as warnings.
 */
@Component
public class ContactConverter {

    private static final Pattern SEPARATORS = Pattern.compile("[\\s\\p{Z}()/.\\-\u2013]");

    private static final Pattern PHONE_NUMBER = Pattern.compile("\\+?[0-9*#]+");

    // only a rough check to detect wrong columns and multiple addresses
    private static final Pattern EMAIL = Pattern.compile("[^\\s@,;<>]+@[^\\s@,;<>]+");

    /**
     * @param columnMappings the field of each column (in the order of the columns), null for a column that is not imported
     * @throws InvalidMappingException if required fields are not mapped, a field is mapped more than once or the combined name is
     *                                 used together with a separate name
     */
    public ConversionResult convert(ExcelTable table, List<ContactField> columnMappings) {
        Map<ContactField, Integer> columnIndexes = toColumnIndexes(table, columnMappings);

        List<Contact> contacts = new ArrayList<>();
        List<ConversionWarning> warnings = new ArrayList<>();
        for (ExcelRow row : table.rows()) {
            convertRow(row, columnIndexes, contacts, warnings);
        }
        return new ConversionResult(contacts, warnings);
    }

    private Map<ContactField, Integer> toColumnIndexes(ExcelTable table, List<ContactField> columnMappings) {
        Map<ContactField, Integer> columnIndexes = new EnumMap<>(ContactField.class);
        for (int i = 0; i < Math.min(table.columnCount(), columnMappings.size()); i++) {
            ContactField field = columnMappings.get(i);
            if (field != null && columnIndexes.put(field, i) != null) {
                throw new InvalidMappingException("phonebook.msg.duplicateMapping", "Field mapped more than once: " + field);
            }
        }

        boolean combinedName = columnIndexes.containsKey(ContactField.LAST_AND_FIRST_NAME);
        if (combinedName && (columnIndexes.containsKey(ContactField.NAME) || columnIndexes.containsKey(ContactField.FIRST_NAME))) {
            throw new InvalidMappingException("phonebook.msg.ambiguousName", "Combined name mapped together with a separate name");
        }
        if (!combinedName && !columnIndexes.containsKey(ContactField.NAME)) {
            throw new InvalidMappingException("phonebook.msg.nameNotMapped", "No column mapped to the name");
        }
        if (Arrays.stream(PhoneType.values()).noneMatch(type -> columnIndexes.containsKey(type.getNumberField()))) {
            throw new InvalidMappingException("phonebook.msg.numberNotMapped", "No column mapped to a phone number");
        }
        return columnIndexes;
    }

    private void convertRow(ExcelRow row, Map<ContactField, Integer> columnIndexes, List<Contact> contacts, List<ConversionWarning> warnings) {
        List<PhoneNumber> phoneNumbers = new ArrayList<>();
        for (PhoneType type : PhoneType.values()) {
            // an area code without a mapped number column is ignored
            if (!columnIndexes.containsKey(type.getNumberField())) {
                continue;
            }
            String areaCode = valueOf(row, columnIndexes, type.getAreaCodeField());
            String number = valueOf(row, columnIndexes, type.getNumberField());
            if (areaCode.isEmpty() && number.isEmpty()) {
                continue;
            }

            String phoneNumber = normalize(areaCode + number);
            if (number.isEmpty() || !PHONE_NUMBER.matcher(phoneNumber).matches()) {
                warnings.add(new ConversionWarning(row.rowNumber(), "phonebook.warning.invalidNumber", (areaCode + " " + number).trim()));
            } else {
                phoneNumbers.add(new PhoneNumber(type, phoneNumber));
            }
        }

        Contact contact = toContact(row, columnIndexes, phoneNumbers, warnings);
        if (contact.name().isEmpty()) {
            warnings.add(new ConversionWarning(row.rowNumber(), "phonebook.warning.noName", ""));
        } else if (phoneNumbers.isEmpty()) {
            warnings.add(new ConversionWarning(row.rowNumber(), "phonebook.warning.noNumber", contact.name()));
        } else {
            contacts.add(contact);
        }
    }

    private Contact toContact(ExcelRow row, Map<ContactField, Integer> columnIndexes, List<PhoneNumber> phoneNumbers,
                              List<ConversionWarning> warnings) {
        String lastName = valueOf(row, columnIndexes, ContactField.NAME);
        String firstName = valueOf(row, columnIndexes, ContactField.FIRST_NAME);
        if (columnIndexes.containsKey(ContactField.LAST_AND_FIRST_NAME)) {
            // a value without comma is used as last name
            String fullName = valueOf(row, columnIndexes, ContactField.LAST_AND_FIRST_NAME);
            lastName = StringUtils.substringBefore(fullName, ",").trim();
            firstName = StringUtils.substringAfter(fullName, ",").trim();
        }

        Address address = new Address(valueOf(row, columnIndexes, ContactField.STREET),
            valueOf(row, columnIndexes, ContactField.POSTAL_CODE), valueOf(row, columnIndexes, ContactField.CITY));
        String email = valueOf(row, columnIndexes, ContactField.EMAIL).trim();
        if (!email.isEmpty() && !EMAIL.matcher(email).matches()) {
            warnings.add(new ConversionWarning(row.rowNumber(), "phonebook.warning.invalidEmail", email));
            email = "";
        }
        return new Contact(lastName, firstName, phoneNumbers, address, email);
    }

    private String valueOf(ExcelRow row, Map<ContactField, Integer> columnIndexes, ContactField field) {
        Integer index = columnIndexes.get(field);
        return index == null ? "" : row.values().get(index);
    }

    private String normalize(String phoneNumber) {
        String result = phoneNumber;
        if (result.startsWith("+") || result.startsWith("00")) {
            // +49 (0) 30 123: the zero is only dialed without the country code
            result = result.replace("(0)", "");
        }
        return SEPARATORS.matcher(result).replaceAll("");
    }
}
