# contacts-converter
Web app that converts contacts from an Excel sheet to a FRITZ!Box or Gigaset phone book (XML).

1. Upload an Excel file (`.xlsx` or `.xls`). The first sheet with content is used, its first row must contain the column headers.
2. Select which columns to import. The columns are preselected based on their headers.
3. Check the converted contacts and download the XML file for FRITZ!Box or Gigaset.

Start the app with `./mvnw spring-boot:run` and open http://localhost:8080.
