package de.fred4jupiter.contacts.converter.phonebook;

/**
 * The phone number types of a contact. The XML value is used in a FRITZ!Box phone book, the LDAP attribute in LDIF files.
 */
public enum PhoneType {

    HOME("home", "homePhone", ContactField.HOME_AREA_CODE, ContactField.HOME_NUMBER),

    MOBILE("mobile", "mobile", ContactField.MOBILE_AREA_CODE, ContactField.MOBILE_NUMBER),

    WORK("work", "telephoneNumber", ContactField.WORK_AREA_CODE, ContactField.WORK_NUMBER);

    private final String xmlValue;

    private final String ldapAttribute;

    private final ContactField areaCodeField;

    private final ContactField numberField;

    PhoneType(String xmlValue, String ldapAttribute, ContactField areaCodeField, ContactField numberField) {
        this.xmlValue = xmlValue;
        this.ldapAttribute = ldapAttribute;
        this.areaCodeField = areaCodeField;
        this.numberField = numberField;
    }

    public String getXmlValue() {
        return xmlValue;
    }

    public String getLdapAttribute() {
        return ldapAttribute;
    }

    public ContactField getAreaCodeField() {
        return areaCodeField;
    }

    public ContactField getNumberField() {
        return numberField;
    }

    public String getMsgKey() {
        return "phonebook.type." + xmlValue;
    }
}
