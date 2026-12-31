package de.fred4jupiter.contacts.converter.web.phonebook;

import de.fred4jupiter.contacts.converter.excel.ExcelTable;
import de.fred4jupiter.contacts.converter.phonebook.ContactField;
import de.fred4jupiter.contacts.converter.phonebook.ConversionResult;

import java.io.Serial;
import java.io.Serializable;
import java.util.ArrayList;
import java.util.List;

/**
 * Keeps the uploaded Excel sheet, the column mapping and the converted contacts in the HTTP session between the steps.
 */
public class PhonebookCommand implements Serializable {

    @Serial
    private static final long serialVersionUID = 1L;

    static final String DEFAULT_PHONEBOOK_NAME = "Telefonbuch";

    static final String DEFAULT_LDAP_BASE_DN = "ou=contacts,dc=example,dc=com";

    private String fileName;

    private ExcelTable table;

    // the mapped field of each column (in the order of the columns), null for a column that is not imported
    private List<ContactField> columnMappings = new ArrayList<>();

    private String phonebookName = DEFAULT_PHONEBOOK_NAME;

    // the entry of the OpenLDAP server the contacts are added to
    private String ldapBaseDn = DEFAULT_LDAP_BASE_DN;

    private ConversionResult result;

    /**
     * Starts over with a new file.
     */
    void setUpload(String fileName, ExcelTable table, List<ContactField> columnMappings) {
        this.fileName = fileName;
        this.table = table;
        this.columnMappings = new ArrayList<>(columnMappings);
        this.result = null;
    }

    public boolean isUploaded() {
        return table != null;
    }

    public boolean isConverted() {
        return result != null;
    }

    public String getFileName() {
        return fileName;
    }

    public ExcelTable getTable() {
        return table;
    }

    public List<ContactField> getColumnMappings() {
        return columnMappings;
    }

    public void setColumnMappings(List<ContactField> columnMappings) {
        this.columnMappings = columnMappings != null ? new ArrayList<>(columnMappings) : new ArrayList<>();
    }

    public String getPhonebookName() {
        return phonebookName;
    }

    public void setPhonebookName(String phonebookName) {
        this.phonebookName = phonebookName;
    }

    public String getLdapBaseDn() {
        return ldapBaseDn;
    }

    public void setLdapBaseDn(String ldapBaseDn) {
        this.ldapBaseDn = ldapBaseDn;
    }

    public ConversionResult getResult() {
        return result;
    }

    void setResult(ConversionResult result) {
        this.result = result;
    }
}
