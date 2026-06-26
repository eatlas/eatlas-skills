#!/usr/bin/env python3
"""Render ISO 19115-3 cit:citedResponsibleParty XML for dataset authors.

Stdlib only. Input is a resolved JSON spec produced (and reviewed) by the
agent; this script is purely deterministic rendering that follows the NESP MaC
community guide (Appendix B).

JSON input (stdin or --in):
{
  "authors": [
    {
      "role": "principalInvestigator",          # or "collaborator"
      "individual_name": "Clark, Tara",          # "Family, Given", no title
      "orcid": "https://orcid.org/0000-...",     # optional
      "email": "tara_clark@uow.edu.au",          # optional (PI only by convention)
      "org_name": "University of Wollongong",    # optional; must match ROR name
      "ror": "https://ror.org/00jtmb277",        # optional
      "delivery_point": "School of Science",      # optional (sub-unit / dept)
      "city": "Wollongong",                       # optional
      "administrative_area": "New South Wales",   # optional (state, long form)
      "country": "Australia",                      # optional
      "point_of_contact": false                    # optional; emit pointOfContact block
    }
  ]
}

Output: the citedResponsibleParty fragment, followed (if any author has
point_of_contact=true) by the matching pointOfContact fragment. Paste the
fragments into the CI_Citation / MD_DataIdentification of the full record.
"""
from __future__ import annotations

import argparse
import json
import sys
from xml.sax.saxutils import escape

ROLE_CODELIST = (
    "http://standards.iso.org/iso/19115/resources/Codelists/cat/codelists.xml#CI_RoleCode"
)
I = "  "  # one indent level


def _anchor_identifier(value_url: str, code_text: str, codespace: str,
                       description: str | None, depth: int) -> list[str]:
    pad = I * depth
    out = [
        f"{pad}<cit:partyIdentifier>",
        f"{pad}{I}<mcc:MD_Identifier>",
        f"{pad}{I}{I}<mcc:code>",
        f'{pad}{I}{I}{I}<gcx:Anchor xlink:href="{escape(value_url)}">{escape(code_text)}</gcx:Anchor>',
        f"{pad}{I}{I}</mcc:code>",
        f"{pad}{I}{I}<mcc:codeSpace>",
        f"{pad}{I}{I}{I}<gco:CharacterString>{escape(codespace)}</gco:CharacterString>",
        f"{pad}{I}{I}</mcc:codeSpace>",
    ]
    if description:
        out += [
            f"{pad}{I}{I}<mcc:description>",
            f"{pad}{I}{I}{I}<gco:CharacterString>{escape(description)}</gco:CharacterString>",
            f"{pad}{I}{I}</mcc:description>",
        ]
    out += [
        f"{pad}{I}</mcc:MD_Identifier>",
        f"{pad}</cit:partyIdentifier>",
    ]
    return out


def _online_resource(url: str, name: str, depth: int) -> list[str]:
    pad = I * depth
    return [
        f"{pad}<cit:onlineResource>",
        f"{pad}{I}<cit:CI_OnlineResource>",
        f"{pad}{I}{I}<cit:linkage>",
        f"{pad}{I}{I}{I}<gco:CharacterString>{escape(url)}</gco:CharacterString>",
        f"{pad}{I}{I}</cit:linkage>",
        f"{pad}{I}{I}<cit:protocol>",
        f"{pad}{I}{I}{I}<gco:CharacterString>WWW:LINK-1.0-http--link</gco:CharacterString>",
        f"{pad}{I}{I}</cit:protocol>",
        f"{pad}{I}{I}<cit:name>",
        f"{pad}{I}{I}{I}<gco:CharacterString>{escape(name)}</gco:CharacterString>",
        f"{pad}{I}{I}</cit:name>",
        f"{pad}{I}</cit:CI_OnlineResource>",
        f"{pad}</cit:onlineResource>",
    ]


def _address(author: dict, depth: int) -> list[str]:
    pad = I * depth
    fields = []
    if author.get("delivery_point"):
        fields.append(("administrativeArea_dp", "deliveryPoint", author["delivery_point"]))
    if author.get("city"):
        fields.append(("city", "city", author["city"]))
    if author.get("administrative_area"):
        fields.append(("administrativeArea", "administrativeArea", author["administrative_area"]))
    if author.get("country"):
        fields.append(("country", "country", author["country"]))
    if author.get("email"):
        fields.append(("email", "electronicMailAddress", author["email"]))

    if not fields:
        return [f"{pad}<cit:address />"]

    out = [
        f"{pad}<cit:address>",
        f"{pad}{I}<cit:CI_Address>",
    ]
    for _, tag, value in fields:
        out += [
            f"{pad}{I}{I}<cit:{tag}>",
            f"{pad}{I}{I}{I}<gco:CharacterString>{escape(str(value))}</gco:CharacterString>",
            f"{pad}{I}{I}</cit:{tag}>",
        ]
    out += [
        f"{pad}{I}</cit:CI_Address>",
        f"{pad}</cit:address>",
    ]
    return out


def _individual(author: dict, depth: int) -> list[str]:
    pad = I * depth
    out = [
        f"{pad}<cit:individual>",
        f"{pad}{I}<cit:CI_Individual>",
        f"{pad}{I}{I}<cit:name>",
        f"{pad}{I}{I}{I}<gco:CharacterString>{escape(author.get('individual_name', ''))}</gco:CharacterString>",
        f"{pad}{I}{I}</cit:name>",
        f"{pad}{I}{I}<cit:contactInfo>",
        f"{pad}{I}{I}{I}<cit:CI_Contact>",
    ]
    out += _address(author, depth + 4)
    orcid = author.get("orcid")
    if orcid:
        out += _online_resource(orcid, "ORCID", depth + 4)
    out += [
        f"{pad}{I}{I}{I}</cit:CI_Contact>",
        f"{pad}{I}{I}</cit:contactInfo>",
    ]
    if orcid:
        oid = orcid.rsplit("/", 1)[-1]
        out += _anchor_identifier(orcid, oid, "orcid.org", None, depth + 2)
    out += [
        f"{pad}{I}</cit:CI_Individual>",
        f"{pad}</cit:individual>",
    ]
    return out


def _organisation(author: dict, depth: int) -> list[str]:
    pad = I * depth
    ror = author.get("ror")
    out = [
        f"{pad}<cit:CI_Organisation>",
        f"{pad}{I}<cit:name>",
        f"{pad}{I}{I}<gco:CharacterString>{escape(author.get('org_name', ''))}</gco:CharacterString>",
        f"{pad}{I}</cit:name>",
        f"{pad}{I}<cit:contactInfo>",
        f"{pad}{I}{I}<cit:CI_Contact>",
        f"{pad}{I}{I}{I}<cit:address />",
    ]
    if ror:
        out += _online_resource(ror, "ROR ID", depth + 3)
    out += [
        f"{pad}{I}{I}</cit:CI_Contact>",
        f"{pad}{I}</cit:contactInfo>",
    ]
    if ror:
        rid = ror.rsplit("/", 1)[-1]
        out += _anchor_identifier(ror, rid, "ror.org", None, depth + 1)
    out += _individual(author, depth + 1)
    out += [f"{pad}</cit:CI_Organisation>"]
    return out


def _responsibility(author: dict, wrapper: str, role: str, depth: int) -> list[str]:
    pad = I * depth
    out = [
        f"{pad}<{wrapper}>",
        f"{pad}{I}<cit:CI_Responsibility>",
        f"{pad}{I}{I}<cit:role>",
        f'{pad}{I}{I}{I}<cit:CI_RoleCode codeList="{ROLE_CODELIST}" codeListValue="{escape(role)}" />',
        f"{pad}{I}{I}</cit:role>",
        f"{pad}{I}{I}<cit:party>",
    ]
    if author.get("org_name"):
        out += _organisation(author, depth + 3)
    else:
        # No organisation: individual recorded directly under the party.
        out += _individual_as_party(author, depth + 3)
    out += [
        f"{pad}{I}{I}</cit:party>",
        f"{pad}{I}</cit:CI_Responsibility>",
        f"{pad}</{wrapper}>",
    ]
    return out


def _individual_as_party(author: dict, depth: int) -> list[str]:
    """CI_Individual directly under cit:party (person with no organisation)."""
    block = _individual(author, depth)
    # Strip the outer cit:individual wrapper, keep CI_Individual.
    return block[1:-1]


def build(spec: dict) -> str:
    authors = spec.get("authors", [])
    lines: list[str] = []
    lines.append("<!-- cit:citedResponsibleParty blocks: paste into mri:citation / cit:CI_Citation -->")
    for a in authors:
        role = a.get("role") or "collaborator"
        lines += _responsibility(a, "cit:citedResponsibleParty", role, 0)
        lines.append("")

    poc = [a for a in authors if a.get("point_of_contact")]
    if poc:
        lines.append("<!-- mri:pointOfContact block(s): paste into mri:MD_DataIdentification -->")
        for a in poc:
            lines += _responsibility(a, "mri:pointOfContact", "pointOfContact", 0)
            lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--in", dest="infile", help="Input JSON file (default: stdin).")
    args = ap.parse_args(argv)
    raw = open(args.infile, encoding="utf-8").read() if args.infile else sys.stdin.read()
    spec = json.loads(raw)
    sys.stdout.write(build(spec))


if __name__ == "__main__":
    main()
