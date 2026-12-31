package de.fred4jupiter.contacts.converter.phonebook;

import java.util.List;

/**
 * The contact fields a column of an uploaded Excel sheet can be mapped to.
 */
public enum ContactField {

    NAME("phonebook.field.name", "name", "nachname", "familienname", "lastname", "surname", "fullname", "kontakt"),

    /**
     * Both names in one column in the format "last name, first name", used instead of the two separate fields.
     */
    LAST_AND_FIRST_NAME("phonebook.field.lastAndFirstName", "namevorname", "nachnamevorname", "familiennamevorname", "lastnamefirstname",
        "surnamefirstname"),

    FIRST_NAME("phonebook.field.firstName", "vorname", "firstname", "givenname"),

    HOME_AREA_CODE("phonebook.field.homeAreaCode", "vorwahl", "areacode"),

    HOME_NUMBER("phonebook.field.homeNumber", "telefon", "telefonnummer", "telefonprivat", "tel", "festnetz", "rufnummer", "phone",
        "phonenumber", "homephone"),

    MOBILE_AREA_CODE("phonebook.field.mobileAreaCode", "mobilvorwahl", "vorwahlmobil"),

    MOBILE_NUMBER("phonebook.field.mobileNumber", "mobil", "mobiltelefon", "mobilnummer", "handy", "handynummer", "mobile", "mobilephone",
        "cellphone"),

    WORK_AREA_CODE("phonebook.field.workAreaCode", "vorwahlgeschäftlich", "vorwahlarbeit"),

    WORK_NUMBER("phonebook.field.workNumber", "geschäftlich", "telefongeschäftlich", "arbeit", "büro", "dienstlich", "firma", "work",
        "workphone", "businessphone"),

    STREET("phonebook.field.street", "straße", "strasse", "straßehausnummer", "strassehausnummer", "straßenr", "strassenr", "street",
        "streetaddress"),

    POSTAL_CODE("phonebook.field.postalCode", "plz", "postleitzahl", "postalcode", "postcode", "zip", "zipcode"),

    CITY("phonebook.field.city", "ort", "wohnort", "stadt", "city", "town"),

    EMAIL("phonebook.field.email", "email", "emailadresse", "emailaddress", "mail", "mailadresse", "emailprivat");

    private final String msgKey;

    // normalized column headers (lower case, only letters and digits) that are mapped to this field automatically
    private final List<String> headerAliases;

    ContactField(String msgKey, String... headerAliases) {
        this.msgKey = msgKey;
        this.headerAliases = List.of(headerAliases);
    }

    public String getMsgKey() {
        return msgKey;
    }

    boolean matchesHeader(String normalizedHeader) {
        return headerAliases.contains(normalizedHeader);
    }
}
