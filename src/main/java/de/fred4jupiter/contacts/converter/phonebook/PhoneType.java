package de.fred4jupiter.contacts.converter.phonebook;

/**
 * The phone number types of a contact. The XML value is used in a FRITZ!Box phone book.
 */
public enum PhoneType {

    HOME("home", ContactField.HOME_AREA_CODE, ContactField.HOME_NUMBER),

    MOBILE("mobile", ContactField.MOBILE_AREA_CODE, ContactField.MOBILE_NUMBER),

    WORK("work", ContactField.WORK_AREA_CODE, ContactField.WORK_NUMBER);

    private final String xmlValue;

    private final ContactField areaCodeField;

    private final ContactField numberField;

    PhoneType(String xmlValue, ContactField areaCodeField, ContactField numberField) {
        this.xmlValue = xmlValue;
        this.areaCodeField = areaCodeField;
        this.numberField = numberField;
    }

    public String getXmlValue() {
        return xmlValue;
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
