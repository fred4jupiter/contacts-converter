package de.fred4jupiter.contacts.converter.phonebook;

import org.springframework.stereotype.Component;
import org.w3c.dom.Document;
import org.w3c.dom.Element;

import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;
import javax.xml.transform.OutputKeys;
import javax.xml.transform.Transformer;
import javax.xml.transform.TransformerException;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;
import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.time.Instant;
import java.util.List;

/**
 * Writes contacts in the XML format of a FRITZ!Box phone book. The format has no postal address.
 */
@Component
public class FritzboxPhonebookWriter {

    public byte[] write(String phonebookName, List<Contact> contacts, Instant modificationTime) {
        try {
            Document document = DocumentBuilderFactory.newDefaultInstance().newDocumentBuilder().newDocument();
            Element phonebooks = document.createElement("phonebooks");
            document.appendChild(phonebooks);
            Element phonebook = appendElement(phonebooks, "phonebook");
            phonebook.setAttribute("name", XmlText.clean(phonebookName));

            int uniqueId = 1;
            for (Contact contact : contacts) {
                appendContact(phonebook, contact, uniqueId++, modificationTime);
            }
            return toBytes(document);
        } catch (ParserConfigurationException | TransformerException e) {
            throw new IllegalStateException("Could not create phone book XML", e);
        }
    }

    private void appendContact(Element phonebook, Contact contact, int uniqueId, Instant modificationTime) {
        Element element = appendElement(phonebook, "contact");
        appendElement(element, "category").setTextContent("0");
        appendElement(appendElement(element, "person"), "realName").setTextContent(XmlText.clean(contact.name()));

        List<PhoneNumber> phoneNumbers = contact.phoneNumbers();
        Element telephony = appendElement(element, "telephony");
        telephony.setAttribute("nid", String.valueOf(phoneNumbers.size()));
        for (int id = 0; id < phoneNumbers.size(); id++) {
            Element number = appendElement(telephony, "number");
            number.setAttribute("type", phoneNumbers.get(id).type().getXmlValue());
            // the first number is the main number
            number.setAttribute("prio", id == 0 ? "1" : "0");
            number.setAttribute("id", String.valueOf(id));
            number.setTextContent(phoneNumbers.get(id).number());
        }

        Element services = appendElement(element, "services");
        if (!contact.email().isEmpty()) {
            services.setAttribute("nid", "1");
            Element email = appendElement(services, "email");
            email.setAttribute("classifier", "private");
            email.setAttribute("id", "0");
            email.setTextContent(XmlText.clean(contact.email()));
        }
        appendElement(element, "setup");
        appendElement(element, "mod_time").setTextContent(String.valueOf(modificationTime.getEpochSecond()));
        appendElement(element, "uniqueid").setTextContent(String.valueOf(uniqueId));
    }

    private Element appendElement(Element parent, String name) {
        Element element = parent.getOwnerDocument().createElement(name);
        parent.appendChild(element);
        return element;
    }

    private byte[] toBytes(Document document) throws TransformerException {
        Transformer transformer = TransformerFactory.newDefaultInstance().newTransformer();
        transformer.setOutputProperty(OutputKeys.ENCODING, StandardCharsets.UTF_8.name());
        transformer.setOutputProperty(OutputKeys.OMIT_XML_DECLARATION, "yes");
        transformer.setOutputProperty(OutputKeys.INDENT, "yes");
        transformer.setOutputProperty("{http://xml.apache.org/xslt}indent-amount", "4");

        ByteArrayOutputStream out = new ByteArrayOutputStream();
        // written here, because the transformer adds no line break after the declaration
        out.writeBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n".getBytes(StandardCharsets.UTF_8));
        transformer.transform(new DOMSource(document), new StreamResult(out));
        return out.toByteArray();
    }
}
