package de.fred4jupiter.contacts.converter.excel;

import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellReference;
import org.springframework.stereotype.Component;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * Reads the first sheet with content of an Excel file (xlsx or xls). The first row that is not blank is the header row.
 */
@Component
public class ExcelReader {

    /**
     * @throws ExcelImportException if the file cannot be read or contains no data
     */
    public ExcelTable read(byte[] content) {
        List<ExcelRow> rows = List.of();
        String sheetName = null;

        try (Workbook workbook = WorkbookFactory.create(new ByteArrayInputStream(content))) {
            for (int i = 0; i < workbook.getNumberOfSheets() && rows.isEmpty(); i++) {
                Sheet sheet = workbook.getSheetAt(i);
                sheetName = sheet.getSheetName();
                rows = readRows(sheet);
            }
        } catch (IOException | RuntimeException e) {
            // POI reports unknown, damaged and password protected files with various runtime exceptions
            throw new ExcelImportException("phonebook.msg.unreadableFile", "Could not read Excel file: " + e.getMessage(), e);
        }

        if (rows.size() < 2) {
            throw new ExcelImportException("phonebook.msg.noData", "The Excel file contains no data rows");
        }
        return toTable(sheetName, rows);
    }

    private List<ExcelRow> readRows(Sheet sheet) {
        DataFormatter formatter = new DataFormatter(Locale.ROOT);
        formatter.setUseCachedValuesForFormulaCells(true);

        List<ExcelRow> rows = new ArrayList<>();
        for (Row row : sheet) {
            List<String> values = new ArrayList<>();
            for (Cell cell : row) {
                String value = readValue(cell, formatter);
                if (!value.isEmpty()) {
                    while (values.size() < cell.getColumnIndex()) {
                        values.add("");
                    }
                    values.add(value);
                }
            }
            if (!values.isEmpty()) {
                rows.add(new ExcelRow(row.getRowNum() + 1, values));
            }
        }
        return rows;
    }

    private String readValue(Cell cell, DataFormatter formatter) {
        CellType type = cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
        if (type == CellType.ERROR) {
            return "";
        }

        String formatted = StringUtils.strip(formatter.formatCellValue(cell).replace('\u00a0', ' '));
        if (type != CellType.NUMERIC || DateUtil.isCellDateFormatted(cell)) {
            return formatted;
        }

        // Phone numbers are often stored as numbers. Keep the cell format if it only adds leading zeros or separators,
        // but not if it changes the digits (e.g. 4.57E+11 or 123.00).
        String plain = new BigDecimal(cell.getNumericCellValue()).stripTrailingZeros().toPlainString();
        if (!StringUtils.isNumeric(plain)) {
            return formatted;
        }
        String formattedDigits = StringUtils.stripStart(formatted.replaceAll("\\D", ""), "0");
        return formattedDigits.equals(StringUtils.stripStart(plain, "0")) ? formatted : plain;
    }

    private ExcelTable toTable(String sheetName, List<ExcelRow> rows) {
        int columnCount = rows.stream().mapToInt(row -> row.values().size()).max().orElse(0);
        List<ExcelRow> paddedRows = rows.stream().map(row -> pad(row, columnCount)).toList();

        List<String> headers = paddedRows.getFirst().values();
        List<ExcelColumn> columns = new ArrayList<>();
        for (int i = 0; i < columnCount; i++) {
            columns.add(new ExcelColumn(CellReference.convertNumToColString(i), headers.get(i)));
        }
        return new ExcelTable(sheetName, columns, paddedRows.subList(1, paddedRows.size()));
    }

    private ExcelRow pad(ExcelRow row, int columnCount) {
        List<String> values = new ArrayList<>(row.values());
        while (values.size() < columnCount) {
            values.add("");
        }
        return new ExcelRow(row.rowNumber(), values);
    }
}
