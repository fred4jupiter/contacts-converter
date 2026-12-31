# CardDAV server for local use
Starts the CardDAV server [Radicale](https://radicale.org) and the web UI [InfCloud](https://inf-it.com/open-source/clients/infcloud/).

1. Optional: copy the file `contacts.vcf` exported by the app to `vcards/`.
2. Run `docker compose up -d` in this directory.
3. Log in with the user `admin` and the password `admin`:
   - http://localhost:8082 to add, edit and delete contacts
   - http://localhost:8082/radicale/ to create, rename, delete, upload and download address books

Use the URL `http://localhost:5232/admin/contacts/` to connect a CardDAV client, e.g. Thunderbird.

## Import
All `vcards/*.vcf` files are imported into the address book `contacts` on every `docker compose up -d`. Existing contacts are
skipped and not updated, so changes made in the web UI are kept. A contact deleted in the web UI is added again as long as it is
contained in a file. Show the result with `docker compose logs vcard-import`.

Contacts without a `UID` (like those exported by the app) are recognized by their name.

## Settings
Set these variables in a file `.env` in this directory:

| Variable               | Default     |                                                                      |
|------------------------|-------------|----------------------------------------------------------------------|
| `CARDDAV_USER`         | `admin`     | each user has separate address books                                 |
| `CARDDAV_PASSWORD`     | `admin`     |                                                                      |
| `CARDDAV_PORT`         | `5232`      |                                                                      |
| `CARDDAV_UI_PORT`      | `8082`      |                                                                      |
| `CARDDAV_BIND_ADDRESS` | `127.0.0.1` | `0.0.0.0` allows access to the CardDAV server from other devices     |

Change the password before you allow access from other devices. The connection is not encrypted, so only do this in a trusted
network. The web UI can only be reached from this computer, because InfCloud is no longer actively developed.

`docker compose down` keeps the contacts, `docker compose down -v` deletes **all address books**.
