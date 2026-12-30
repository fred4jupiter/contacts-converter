package de.fred4jupiter.contacts.converter.hosting;

import org.springframework.beans.factory.annotation.Value;
import org.springframework.stereotype.Component;

import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.Optional;
import java.util.Set;
import java.util.UUID;

/**
 * Stores the hosted phone book files in a directory, so that they are still available after a restart. The random id is
 * the only protection of a file, therefore the ids must never be listed.
 */
@Component
public class HostedPhonebookStore {

    // FRITZ!Box and Gigaset
    private static final Set<String> ROOT_ELEMENTS = Set.of("phonebooks", "list");

    private final Path directory;

    public HostedPhonebookStore(@Value("${contacts-converter.hosting.directory}") Path directory) {
        this.directory = directory.toAbsolutePath();
    }

    /**
     * @return the id of the new file
     * @throws InvalidPhonebookFileException if the content is not a phone book XML file
     */
    public UUID add(byte[] xml) throws IOException {
        UUID id = UUID.randomUUID();
        write(id, xml);
        return id;
    }

    /**
     * @return false if there is no file with this id
     * @throws InvalidPhonebookFileException if the content is not a phone book XML file
     */
    public boolean replace(UUID id, byte[] xml) throws IOException {
        if (!exists(id)) {
            return false;
        }
        write(id, xml);
        return true;
    }

    public boolean exists(UUID id) {
        return Files.isRegularFile(toPath(id));
    }

    public Optional<byte[]> read(UUID id) throws IOException {
        try {
            return Optional.of(Files.readAllBytes(toPath(id)));
        } catch (NoSuchFileException e) {
            return Optional.empty();
        }
    }

    public boolean delete(UUID id) throws IOException {
        return Files.deleteIfExists(toPath(id));
    }

    private Path toPath(UUID id) {
        return directory.resolve(id + ".xml");
    }

    private void write(UUID id, byte[] xml) throws IOException {
        validate(xml);
        Files.createDirectories(directory);
        // moved after writing, so that a download never gets an incomplete file
        Path tempFile = Files.createTempFile(directory, "upload", ".tmp");
        try {
            Files.write(tempFile, xml);
            Files.move(tempFile, toPath(id), StandardCopyOption.REPLACE_EXISTING);
        } finally {
            Files.deleteIfExists(tempFile);
        }
    }

    private void validate(byte[] xml) {
        XMLInputFactory factory = XMLInputFactory.newDefaultFactory();
        // Gigaset files have a DOCTYPE: it is skipped, but no entities are resolved
        factory.setProperty(XMLInputFactory.SUPPORT_DTD, false);
        factory.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, false);
        try {
            XMLStreamReader reader = factory.createXMLStreamReader(new ByteArrayInputStream(xml));
            while (!reader.isStartElement()) {
                reader.next();
            }
            if (!ROOT_ELEMENTS.contains(reader.getLocalName())) {
                throw new InvalidPhonebookFileException("Unexpected root element: " + reader.getLocalName());
            }
            // read to the end to make sure that the file is well-formed
            while (reader.hasNext()) {
                reader.next();
            }
        } catch (XMLStreamException e) {
            throw new InvalidPhonebookFileException("Not a well-formed XML file", e);
        }
    }
}
