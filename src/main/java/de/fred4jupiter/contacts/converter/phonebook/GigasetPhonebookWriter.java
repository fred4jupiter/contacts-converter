package de.fred4jupiter.contacts.converter.phonebook;

import org.apache.commons.lang3.StringUtils;
import org.springframework.stereotype.Component;

import javax.xml.stream.XMLOutputFactory;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamWriter;
import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.List;

/**
 * Writes contacts in the XML format of a Gigaset phone book. An entry has two numbers of each type, only the first one
 * is used because a contact has at most one number of each type.
 */
@Component
public class GigasetPhonebookWriter {

    public byte[] write(List<Contact> contacts) {
        try {
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            // a stream writer keeps the order of the attributes, a DOM document would sort them
            XMLStreamWriter writer = XMLOutputFactory.newDefaultFactory().createXMLStreamWriter(out, StandardCharsets.UTF_8.name());
            writer.writeStartDocument(StandardCharsets.UTF_8.name(), "1.0");
            writer.writeCharacters("\n");
            writer.writeDTD("<!DOCTYPE LocalDirectory>");
            writer.writeCharacters("\n");
            writer.writeStartElement("list");
            for (Contact contact : contacts) {
                writer.writeCharacters("\n    ");
                writeEntry(writer, contact);
            }
            writer.writeCharacters("\n");
            writer.writeEndElement();
            writer.writeEndDocument();
            writer.close();
            return out.toByteArray();
        } catch (XMLStreamException e) {
            throw new IllegalStateException("Could not create phone book XML", e);
        }
    }

    private void writeEntry(XMLStreamWriter writer, Contact contact) throws XMLStreamException {
        String surname = contact.lastName();
        String firstName = contact.firstName();
        if (firstName.isEmpty()) {
            // a single name column may contain "last name, first name"
            firstName = StringUtils.substringAfter(surname, ",");
            surname = StringUtils.substringBefore(surname, ",");
        }

        writer.writeEmptyElement("entry");
        writeName(writer, "surname", surname);
        writeName(writer, "name", firstName);
        writeNumbers(writer, "office", contact, PhoneType.WORK);
        writeNumbers(writer, "mobile", contact, PhoneType.MOBILE);
        writeNumbers(writer, "home", contact, PhoneType.HOME);
    }

    private void writeName(XMLStreamWriter writer, String attribute, String value) throws XMLStreamException {
        writer.writeAttribute(attribute, StringUtils.normalizeSpace(XmlText.clean(value)));
    }

    private void writeNumbers(XMLStreamWriter writer, String attribute, Contact contact, PhoneType type) throws XMLStreamException {
        String number = contact.phoneNumbers().stream()
            .filter(phoneNumber -> phoneNumber.type() == type)
            .map(PhoneNumber::number)
            .findFirst().orElse("");
        writer.writeAttribute(attribute + "1", number);
        writer.writeAttribute(attribute + "2", "");
    }
}
