# OpenLDAP for local use
Starts an OpenLDAP server and [phpLDAPadmin](https://github.com/leenooks/phpLDAPadmin) to maintain the entries in the browser.

1. Optional: copy the file `contacts_openldap.ldif` exported by the app (base DN `ou=contacts,dc=example,dc=com`) to `ldif/`.
2. Run `docker compose up -d` in this directory.
3. Open http://localhost:8081 and log in with the DN `cn=admin,dc=example,dc=com` and the password `admin`.

The LDAP server is available at `ldap://localhost:389`. Both ports can only be reached from this computer.

## Import
All `ldif/*.ldif` files are imported on every `docker compose up -d`. Existing entries are skipped and not updated, so an entry
deleted in the web UI is added again as long as it is contained in a file. Show the result with `docker compose logs ldif-import`.

## Settings
Set these variables in a file `.env` in this directory:

| Variable              | Default             |                                                       |
|-----------------------|---------------------|-------------------------------------------------------|
| `LDAP_SUFFIX`         | `dc=example,dc=com` | must start with `dc=`, the contacts are in `ou=contacts` |
| `LDAP_ORGANIZATION`   | `Contacts`          |                                                       |
| `LDAP_ADMIN_PASSWORD` | `admin`             |                                                       |
| `LDAP_PORT`           | `389`               |                                                       |
| `LDAP_UI_PORT`        | `8081`              |                                                       |

The suffix, organization and password are only used when the server is created. To change them later, delete **all entries** with
`docker compose down -v` and start again.
