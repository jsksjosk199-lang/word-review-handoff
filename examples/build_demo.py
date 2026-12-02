"""Regenerate the synthetic demo with python-docx and its dependencies."""

from datetime import datetime
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def without_template_thumbnail(payload):
    """Drop the preview inherited from the library's blank document."""
    thumbnail = "docProps/thumbnail.jpeg"
    root_relationships = "_rels/.rels"
    result = BytesIO()
    with ZipFile(BytesIO(payload)) as original:
        relationships = ET.fromstring(original.read(root_relationships))
        for relationship in list(relationships):
            target = relationship.get("Target", "").lstrip("/")
            if target == thumbnail and relationship.get("Type", "").endswith("/metadata/thumbnail"):
                relationships.remove(relationship)
        with ZipFile(result, "w") as cleaned:
            cleaned.comment = original.comment
            for member in original.infolist():
                if member.filename == thumbnail:
                    continue
                if member.filename == root_relationships:
                    content = ET.tostring(relationships, encoding="utf-8", xml_declaration=True)
                else:
                    content = original.read(member)
                cleaned.writestr(member, content)
    return result.getvalue()


def main():
    document = Document()
    document.core_properties.author = "Demo fixture"
    document.core_properties.last_modified_by = ""
    document.core_properties.title = "Partner briefing"
    document.core_properties.created = document.core_properties.modified = datetime(2025, 1, 1)
    document.add_heading("Partner briefing", 0)
    invitation = document.add_paragraph("Invitations go out next week.")
    document.add_comment(invitation.runs, "Confirm this point with the field team.", author="Demo Reviewer", initials="DR")
    location = document.add_paragraph("Venue: ")
    location.add_run("T")
    location.add_run("BD")
    draft = document.add_paragraph("Travel reimbursement is ")
    changed_run = draft.add_run("included.")
    revision = OxmlElement("w:ins")
    revision.set(qn("w:id"), "1")
    revision.set(qn("w:author"), "Demo Editor")
    changed_run._element.addprevious(revision)
    revision.append(changed_run._element)
    footer = document.sections[0].footer.paragraphs[0]
    footer.add_run("发布信息待确认")
    result = BytesIO()
    document.save(result)
    Path(__file__).with_name("partner-briefing.docx").write_bytes(without_template_thumbnail(result.getvalue()))


if __name__ == "__main__":
    main()
