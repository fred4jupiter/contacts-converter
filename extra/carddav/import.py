"""Adds the contacts of all vCard files to the address book. Existing contacts are skipped, so changes are kept."""
import base64
import collections
import hashlib
import os
import re
import sys
import urllib.error
import urllib.request
from pathlib import Path

USER = os.environ["CARDDAV_USER"]
PASSWORD = os.environ["CARDDAV_PASSWORD"]
ADDRESS_BOOK = f"{os.environ['CARDDAV_URL']}/{urllib.request.quote(USER)}/contacts/"

CREATE_ADDRESS_BOOK = """<?xml version="1.0" encoding="UTF-8"?>
<mkcol xmlns="DAV:" xmlns:CR="urn:ietf:params:xml:ns:carddav">
  <set><prop>
    <resourcetype><collection/><CR:addressbook/></resourcetype>
    <displayname>Contacts</displayname>
  </prop></set>
</mkcol>"""


def request(method, url, body=None, headers=None):
    """Returns the HTTP status code and the response text."""
    credentials = base64.b64encode(f"{USER}:{PASSWORD}".encode()).decode()
    data = None if body is None else body.encode()
    req = urllib.request.Request(url, data, {"Authorization": f"Basic {credentials}", **(headers or {})}, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30) as response:
            return response.status, response.read().decode(errors="replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode(errors="replace")


def create_address_book():
    status, text = request("PROPFIND", ADDRESS_BOOK, headers={"Depth": "0"})
    if status == 404:
        status, text = request("MKCOL", ADDRESS_BOOK, CREATE_ADDRESS_BOOK, {"Content-Type": "application/xml; charset=utf-8"})
    if status not in (201, 207):
        sys.exit(f"Could not create the address book: {status} {text}")


def property_value(vcard, name):
    unfolded = re.sub(r"\r?\n[ \t]", "", vcard)
    match = re.search(rf"^{name}(?:;[^:\r\n]*)?:(.*?)\r?$", unfolded, re.IGNORECASE | re.MULTILINE)
    return match.group(1).strip() if match else ""


def import_file(file):
    """Returns the numbers of added, existing and failed contacts."""
    text = file.read_text(encoding="utf-8-sig")
    vcards = re.findall(r"^BEGIN:VCARD\s*?$.*?^END:VCARD\s*?$", text, re.IGNORECASE | re.MULTILINE | re.DOTALL)
    if not vcards:
        raise ValueError("no vCards found")

    results = collections.Counter()
    names = collections.Counter()
    for vcard in vcards:
        name = property_value(vcard, "FN")
        uid = property_value(vcard, "UID")
        if not uid:
            # the exported files have no id: derived from the name, so that the contact is found again on the next start
            names[name] += 1
            uid = hashlib.sha256(f"{name}\n{names[name]}".encode()).hexdigest()[:32]
            vcard = re.sub(r"^END:VCARD", f"UID:{uid}\r\nEND:VCARD", vcard, flags=re.IGNORECASE | re.MULTILINE)
        file_name = hashlib.sha256(uid.encode()).hexdigest()[:32] + ".vcf"

        status, response = request("PUT", ADDRESS_BOOK + file_name, vcard + "\r\n",
                                   {"Content-Type": "text/vcard; charset=utf-8", "If-None-Match": "*"})
        if status == 201:
            results["added"] += 1
        elif status in (409, 412):
            # 409: the id is used by a contact with another file name
            results["existing"] += 1
        else:
            results["failed"] += 1
            print(f"  {name}: {status} {response}")
    return results


def main():
    create_address_book()
    files = sorted(Path("/vcards").glob("*.vcf"))
    if not files:
        print("No vCard files to import")

    failed = False
    for file in files:
        try:
            results = import_file(file)
        except (OSError, ValueError) as e:
            print(f"{file.name}: could not be read: {e}")
            failed = True
            continue
        print(f"{file.name}: {results['added']} added, {results['existing']} already existed, {results['failed']} failed")
        failed = failed or results["failed"] > 0
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
