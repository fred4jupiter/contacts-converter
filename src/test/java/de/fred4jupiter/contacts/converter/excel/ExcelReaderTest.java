package de.fred4jupiter.contacts.converter.excel;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.springframework.core.io.ClassPathResource;

import java.io.ByteArrayOutputStream;
import java.io.IOException;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class ExcelReaderTest {

    private final ExcelReader excelReader = new ExcelReader();

    @Test
    void readsExampleAndSkipsBlankRows() throws IOException {
        ExcelTable table = excelReader.read(new ClassPathResource("phonebook-example.xlsx").getContentAsByteArray());

        assertThat(table.sheetName()).isEqualTo("Telefon-Verzeichnis");
        assertThat(table.columns()).extracting(ExcelColumn::header)
            .containsExactly("Name, Vorname", "Straße", "PLZ", "Ort", "Telefon", "", "Mobil", "", "Notizen");
        assertThat(table.rows()).singleElement().satisfies(row -> {
            assertThat(row.rowNumber()).isEqualTo(2);
            assertThat(row.values()).containsExactly("Feuerstein, Alf", "Sonstwostr. 1", "12345", "Berlin", "02345", "6546548", "0165", "45678345", "");
        });
    }

    @Test
    void numericCellsKeepAllDigits() throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            var sheet = workbook.createSheet();
            sheet.createRow(0).createCell(0).setCellValue("Header");
            Row row = sheet.createRow(1);
            row.createCell(0).setCellValue(491701234567d);
            formattedCell(workbook, row, 1, 1234567, "0.00");
            formattedCell(workbook, row, 2, 1701234567, "00000000000");
            row.createCell(3).setCellFormula("1000+234");
            workbook.getCreationHelper().createFormulaEvaluator().evaluateAll();

            assertThat(excelReader.read(toBytes(workbook)).rows().getFirst().values())
                .containsExactly("491701234567", "1234567", "01701234567", "1234");
        }
    }

    @Test
    void unreadableFileIsRejected() {
        assertThatThrownBy(() -> excelReader.read("no excel".getBytes()))
            .isInstanceOfSatisfying(ExcelImportException.class, e -> assertThat(e.getMsgKey()).isEqualTo("phonebook.msg.unreadableFile"));
    }

    @Test
    void emptySheetIsRejected() throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            workbook.createSheet();
            byte[] content = toBytes(workbook);
            assertThatThrownBy(() -> excelReader.read(content))
                .isInstanceOfSatisfying(ExcelImportException.class, e -> assertThat(e.getMsgKey()).isEqualTo("phonebook.msg.noData"));
        }
    }

    private void formattedCell(XSSFWorkbook workbook, Row row, int column, double value, String format) {
        CellStyle style = workbook.createCellStyle();
        style.setDataFormat(workbook.createDataFormat().getFormat(format));
        Cell cell = row.createCell(column);
        cell.setCellValue(value);
        cell.setCellStyle(style);
    }

    private byte[] toBytes(XSSFWorkbook workbook) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        workbook.write(out);
        return out.toByteArray();
    }
}
