#!/bin/sh
# Adds the entries of all LDIF files to the server. Existing entries are skipped, other errors are reported.

ADMIN_DN="cn=admin,$LDAP_SUFFIX"

# reads LDIF from stdin, continues after errors
add() {
    ldapadd -x -c -H "$LDAP_URL" -D "$ADMIN_DN" -w "$LDAP_ADMIN_PASSWORD" 2>&1
}

# adds a required entry, 68: already exists
add_required() {
    output=$(add)
    code=$?
    if [ $code -ne 0 ] && [ $code -ne 68 ]; then
        echo "$output"
        exit 1
    fi
}

# the admin can log in to the server without an entry, but phpLDAPadmin requires one
add_required <<EOF
dn: $ADMIN_DN
objectClass: organizationalRole
cn: admin
description: LDAP administrator
EOF

# the parent entry of the contacts, not contained in the exported files
add_required <<EOF
dn: ou=contacts,$LDAP_SUFFIX
objectClass: organizationalUnit
ou: contacts
EOF

failed=0
for file in /ldif/*.ldif; do
    if [ ! -e "$file" ]; then
        echo "No LDIF files to import"
        break
    fi

    output=$(add < "$file")
    code=$?
    total=$(echo "$output" | grep -c '^adding new entry')
    existing=$(echo "$output" | grep -c '^ldap_add: Already exists (68)')
    errors=$(echo "$output" | grep '^ldap_add:' | grep -vc '(68)')
    echo "$(basename "$file"): $((total - existing - errors)) added, $existing already existed, $errors failed"

    # an exit code without a failed entry is e.g. an invalid file
    if [ "$errors" -gt 0 ] || { [ $code -ne 0 ] && [ "$existing" -eq 0 ]; }; then
        echo "$output"
        failed=1
    fi
done
exit $failed
