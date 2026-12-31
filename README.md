# contacts-converter
Web app that converts contacts from an Excel sheet to a FRITZ!Box or Gigaset phone book (XML), to a vCard file (`.vcf`), to an LDIF file for Thunderbird or OpenLDAP or to a CSV file for Google Contacts.

1. Upload an Excel file (`.xlsx` or `.xls`). The first sheet with content is used, its first row must contain the column headers.
2. Select which columns to import. The columns are preselected based on their headers.
   A column in the format "last name, first name" can be split into both names.
3. Check the converted contacts and download the XML file for FRITZ!Box or Gigaset, the vCard file (version 3.0, one file with all contacts), the LDIF file for Thunderbird or OpenLDAP or the CSV file for Google Contacts.

The street, postal code, city and email address are optional. The vCard, LDIF and Google Contacts files contain all of them, the
FRITZ!Box file only the email address and the Gigaset file none of them.

## Import into OpenLDAP
Enter the base DN in step 2, e.g. `ou=contacts,dc=example,dc=com`. This entry must already exist on the server. The contacts use
the object class `inetOrgPerson`, so the schemas `core`, `cosine` and `inetorgperson` are required:

    ldapadd -x -H ldap://localhost -D "cn=admin,dc=example,dc=com" -W -f contacts_openldap.ldif

Contacts that already exist on the server are not updated, add `-c` to skip them and continue. Phone numbers with `*` or `#` and
email addresses with umlauts are omitted, because LDAP does not allow them.

A local OpenLDAP server with web UI that imports the file on startup is available in [extra/open-ldap](extra/open-ldap/README.md).

## Import into a CardDAV server
A local CardDAV server with web UI that imports the vCard file on startup is available in [extra/carddav](extra/carddav/README.md).

## Host a phone book
Upload a FRITZ!Box or Gigaset phone book (XML) at `/hosting` to get a URL (`/hosting/<random id>/phonebook.xml`) from which it can be downloaded.
The file can be replaced without changing the URL. Anyone who knows the URL can download, replace and delete the file.

The files are stored in `data/hosted`, set `contacts-converter.hosting.directory` to change the directory.

## Language
The app is available in English and German. The language of the browser is used unless another one is selected in the navigation bar.

## Start
Start the app with `./mvnw spring-boot:run` and open http://localhost:8080.
