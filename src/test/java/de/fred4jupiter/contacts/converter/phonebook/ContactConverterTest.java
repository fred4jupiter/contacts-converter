package de.fred4jupiter.contacts.converter.phonebook;

import de.fred4jupiter.contacts.converter.excel.ExcelColumn;
import de.fred4jupiter.contacts.converter.excel.ExcelRow;
import de.fred4jupiter.contacts.converter.excel.ExcelTable;
import org.junit.jupiter.api.Test;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

import static de.fred4jupiter.contacts.converter.phonebook.ContactField.CITY;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.EMAIL;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.FIRST_NAME;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.HOME_AREA_CODE;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.HOME_NUMBER;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.LAST_AND_FIRST_NAME;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.MOBILE_AREA_CODE;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.MOBILE_NUMBER;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.NAME;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.POSTAL_CODE;
import static de.fred4jupiter.contacts.converter.phonebook.ContactField.STREET;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class ContactConverterTest {

    private final ContactConverter converter = new ContactConverter();

    private final ColumnMappingSuggester suggester = new ColumnMappingSuggester();

    @Test
    void suggestsAreaCodeForPhoneColumnFollowedByColumnWithoutHeader() {
        ExcelTable table = table(List.of("Name, Vorname", "Ort", "Telefon", "", "Mobil", "", "Notizen"),
            List.of("A", "Berlin", "030", "123", "0165", "456", ""));

        assertThat(suggester.suggestMapping(table))
            .containsExactly(LAST_AND_FIRST_NAME, CITY, HOME_AREA_CODE, HOME_NUMBER, MOBILE_AREA_CODE, MOBILE_NUMBER, null);
    }

    @Test
    void suggestsNumberForSinglePhoneColumn() {
        ExcelTable table = table(List.of("Nachname", "Vorname", "Telefon", ""), List.of("A", "B", "030 123", ""));

        assertThat(suggester.suggestMapping(table)).containsExactly(NAME, FIRST_NAME, HOME_NUMBER, null);
    }

    @Test
    void suggestsCombinedNameBasedOnValues() {
        assertThat(suggester.suggestMapping(table(List.of("Name", "Telefon"), List.of("A, B", "1"), List.of("C, D", "2"), List.of("E", "3"))))
            .containsExactly(LAST_AND_FIRST_NAME, HOME_NUMBER);
        assertThat(suggester.suggestMapping(table(List.of("Name", "Telefon"), List.of("A, B", "1"), List.of("C", "2"))))
            .containsExactly(NAME, HOME_NUMBER);
        assertThat(suggester.suggestMapping(table(List.of("Name", "Vorname"), List.of("A, B", "C")))).containsExactly(NAME, FIRST_NAME);
        assertThat(suggester.suggestMapping(table(List.of("Name, Vorname", "Nachname", "Vorname"), List.of("A, B", "A", "B"))))
            .containsExactly(LAST_AND_FIRST_NAME, null, null);
    }

    @Test
    void splitsCombinedName() {
        ExcelTable table = table(List.of("", ""), List.of("Feuerstein , Alf", "1"), List.of("Company", "2"), List.of(",", "3"));

        ConversionResult result = converter.convert(table, List.of(LAST_AND_FIRST_NAME, HOME_NUMBER));

        assertThat(result.contacts()).containsExactly(
            new Contact("Feuerstein", "Alf", List.of(new PhoneNumber(PhoneType.HOME, "1"))),
            new Contact("Company", "", List.of(new PhoneNumber(PhoneType.HOME, "2"))));
        assertThat(result.warnings()).containsExactly(new ConversionWarning(4, "phonebook.warning.noName", ""));
    }

    @Test
    void doesNotSplitSeparateName() {
        ExcelTable table = table(List.of("", ""), List.of("Company, Inc.", "1"));

        assertThat(converter.convert(table, List.of(NAME, HOME_NUMBER)).contacts())
            .containsExactly(new Contact("Company, Inc.", "", List.of(new PhoneNumber(PhoneType.HOME, "1"))));
    }

    @Test
    void suggestsAddressAndEmail() {
        ExcelTable table = table(List.of("Name", "Straße", "PLZ", "Ort", "E-Mail"), List.of("A", "B", "1", "C", "a@b.de"));

        assertThat(suggester.suggestMapping(table)).containsExactly(NAME, STREET, POSTAL_CODE, CITY, EMAIL);
    }

    @Test
    void convertsAddressAndEmail() {
        ExcelTable table = table(List.of("", "", "", "", "", ""),
            List.of("A", "1", "Hauptstr. 1", "01234", "Berlin", "a@example.com"), List.of("B", "2", "", "", "", "none"));

        ConversionResult result = converter.convert(table, List.of(NAME, HOME_NUMBER, STREET, POSTAL_CODE, CITY, EMAIL));

        assertThat(result.contacts()).containsExactly(
            new Contact("A", "", List.of(new PhoneNumber(PhoneType.HOME, "1")), new Address("Hauptstr. 1", "01234", "Berlin"), "a@example.com"),
            new Contact("B", "", List.of(new PhoneNumber(PhoneType.HOME, "2"))));
        assertThat(result.warnings()).containsExactly(new ConversionWarning(3, "phonebook.warning.invalidEmail", "none"));
    }

    @Test
    void joinsNamesAndNumbers() {
        ExcelTable table = table(List.of("", "", "", "", ""), List.of("Feuerstein", "Alf", "02345/", "654 65-48", "+49 (0) 165 1"));

        ConversionResult result = converter.convert(table, List.of(NAME, FIRST_NAME, HOME_AREA_CODE, HOME_NUMBER, MOBILE_NUMBER));

        assertThat(result.warnings()).isEmpty();
        assertThat(result.contacts()).containsExactly(new Contact("Feuerstein", "Alf",
            List.of(new PhoneNumber(PhoneType.HOME, "023456546548"), new PhoneNumber(PhoneType.MOBILE, "+491651"))));
    }

    @Test
    void reportsRowsThatCannotBeConverted() {
        ExcelTable table = table(List.of("", "", ""),
            List.of("", "030", "1"), List.of("No number", "", ""), List.of("Text", "030", "1 or 2"), List.of("Only area code", "030", ""));

        ConversionResult result = converter.convert(table, List.of(NAME, HOME_AREA_CODE, HOME_NUMBER));

        assertThat(result.contacts()).isEmpty();
        assertThat(result.warnings()).containsExactly(
            new ConversionWarning(2, "phonebook.warning.noName", ""),
            new ConversionWarning(3, "phonebook.warning.noNumber", "No number"),
            new ConversionWarning(4, "phonebook.warning.invalidNumber", "030 1 or 2"),
            new ConversionWarning(4, "phonebook.warning.noNumber", "Text"),
            new ConversionWarning(5, "phonebook.warning.invalidNumber", "030"),
            new ConversionWarning(5, "phonebook.warning.noNumber", "Only area code"));
    }

    @Test
    void rejectsInvalidMappings() {
        assertInvalidMapping("phonebook.msg.nameNotMapped", null, HOME_NUMBER);
        assertInvalidMapping("phonebook.msg.numberNotMapped", NAME, HOME_AREA_CODE);
        assertInvalidMapping("phonebook.msg.duplicateMapping", NAME, NAME);
        assertInvalidMapping("phonebook.msg.ambiguousName", LAST_AND_FIRST_NAME, FIRST_NAME);
    }

    private void assertInvalidMapping(String msgKey, ContactField... mappings) {
        assertThatThrownBy(() -> converter.convert(table(List.of("", "")), Arrays.asList(mappings)))
            .isInstanceOfSatisfying(InvalidMappingException.class, e -> assertThat(e.getMsgKey()).isEqualTo(msgKey));
    }

    @SafeVarargs
    private ExcelTable table(List<String> headers, List<String>... rows) {
        List<ExcelColumn> columns = headers.stream().map(header -> new ExcelColumn("X", header)).toList();
        List<ExcelRow> excelRows = new ArrayList<>();
        for (int i = 0; i < rows.length; i++) {
            excelRows.add(new ExcelRow(i + 2, rows[i]));
        }
        return new ExcelTable("Sheet", columns, excelRows);
    }
}
