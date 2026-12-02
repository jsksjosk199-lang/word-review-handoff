"""Inspect stored review state in a Word handoff. Requires Python 3.10+."""

import argparse
import json
from pathlib import Path, PurePosixPath
import posixpath
import re
import sys
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError


WORD = (
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
)
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
MAX_PART_SIZE = 32 * 1024 * 1024
MAX_XML_TOTAL = 128 * 1024 * 1024
STORIES = {"header", "footer", "footnotes", "endnotes"}
ANCHORS = {"commentRangeStart", "commentReference"}
REVISIONS = {
    "ins", "del", "moveFrom", "moveTo", "pPrChange", "rPrChange", "sectPrChange",
    "tblPrChange", "tblPrExChange", "tblGridChange", "trPrChange", "tcPrChange",
    "cellIns", "cellDel", "cellMerge", "numberingChange",
    "customXmlInsRangeStart", "customXmlDelRangeStart",
    "customXmlMoveFromRangeStart", "customXmlMoveToRangeStart", "moveFromRangeStart", "moveToRangeStart",
}
DEFAULT_MARKERS = re.compile(r"(?<!\w)(?:TODO|TBD|FIXME)(?!\w)|待补充|待确认", re.IGNORECASE)


def word_name(node):
    if node.tag.startswith("{"):
        ns, name = node.tag[1:].split("}", 1)
        if ns in WORD:
            return name
    return None


def attr(node, name):
    return next((node.attrib[key] for ns in WORD if (key := f"{{{ns}}}{name}") in node.attrib), None)


def word_child(node, name):
    return next((item for item in node if word_name(item) == name), None)


def children(node):
    for child in node:
        if child.tag == MC + "AlternateContent":
            branch = child.find(MC + "Fallback")
            if branch is None:
                branch = child.find(MC + "Choice")
            if branch is not None:
                yield from children(branch)
        else:
            yield child


def enabled(value):
    return value is None or value.lower() not in {"0", "false", "off"}


class Package:
    def __init__(self, archive):
        self.archive = archive
        self.parts = {item.filename: item for item in archive.infolist()}
        if len(self.parts) != len(archive.infolist()):
            raise ValueError("duplicate entries in Office package")
        self.bytes_read = 0

    def xml(self, part):
        if part not in self.parts:
            raise ValueError(f"missing package part {part}")
        info = self.parts[part]
        self.bytes_read += info.file_size
        if info.file_size > MAX_PART_SIZE or self.bytes_read > MAX_XML_TOTAL:
            raise ValueError(f"XML size limit exceeded at {part}")
        data = self.archive.read(info)
        if b"<!DOCTYPE" in data.replace(b"\x00", b"").upper():
            raise ValueError(f"unsupported XML doctype in {part}")
        return ET.fromstring(data)

    def relationships(self, part=""):
        path = PurePosixPath(part)
        rels = str(path.parent / "_rels" / (path.name + ".rels"))
        if rels not in self.parts:
            return []
        result = []
        identifiers = set()
        relevant = STORIES | {"officeDocument", "settings", "comments", "commentsExtended"}
        for rel in self.xml(rels).iter(PKG_REL):
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            if kind not in relevant:
                continue
            identifier = rel.get("Id")
            if not identifier or identifier in identifiers:
                raise ValueError(f"missing or duplicate relationship ID in {rels}")
            identifiers.add(identifier)
            if rel.get("TargetMode", "").lower() == "external":
                raise ValueError(f"expected an internal {kind} relationship in {rels}")
            parsed = urlsplit(rel.get("Target", ""))
            target = unquote(parsed.path)
            if not target or parsed.scheme or parsed.netloc or "\\" in target:
                raise ValueError(f"invalid {kind} relationship target in {rels}")
            source = target.lstrip("/") if target.startswith("/") else str(path.parent / target)
            resolved = posixpath.normpath(source)
            if resolved == ".." or resolved.startswith("../"):
                raise ValueError(f"relationship escapes package in {rels}")
            result.append((kind, resolved))
        return result


def only_target(relationships, kind, required=False):
    matches = [target for relation, target in relationships if relation == kind]
    if len(matches) > 1 or (required and not matches):
        raise ValueError(f"expected one internal {kind} relationship")
    return matches[0] if matches else None


def location(part, paragraph, node=None):
    result = {"part": part, "paragraph": paragraph}
    if node is not None:
        identifier = node.get(W14 + "paraId")
        if identifier:
            result["paragraph_id"] = identifier
    return result


def placeholder_text(name, node):
    if name == "t":
        return node.text or ""
    if name in {"tab", "br", "cr"}:
        return " "
    return ""


def scan_story(part, root, markers, anchors):
    paragraphs = []
    findings = []

    def visit(node, current=None, deleted=False):
        name = word_name(node)
        if name == "p":
            current = (location(part, len(paragraphs) + 1, node), [])
            paragraphs.append(current)
        where = current[0] if current is not None else location(part, None)
        if name in ANCHORS and (identifier := attr(node, "id")) is not None:
            locations = anchors.setdefault(identifier, [])
            if where not in locations:
                locations.append(where)
        if name in REVISIONS:
            findings.append({"code": "tracked-revision", "location": where, "kind": name})
        if name == "sdt":
            properties = word_child(node, "sdtPr")
            indicator = word_child(properties, "showingPlcHdr") if properties is not None else None
            if indicator is not None and enabled(attr(indicator, "val")):
                content = word_child(node, "sdtContent")
                found = next((item for item in content.iter() if word_name(item) == "p"), None) if content is not None else None
                indicator_location = location(part, len(paragraphs) + 1, found) if found is not None else where
                findings.append({"code": "content-control-placeholder", "location": indicator_location})
        deleted = deleted or name in {"del", "moveFrom"}
        if current is not None and not deleted:
            current[1].append(placeholder_text(name, node))
        for item in children(node):
            visit(item, current, deleted)

    visit(root)
    for where, pieces in paragraphs:
        matches = {}
        for match in markers.finditer("".join(pieces)):
            marker = match.group(0)
            matches.setdefault(marker.casefold(), marker)
        for marker in matches.values():
            findings.append({"code": "text-placeholder", "location": where, "marker": marker})
    return findings, len(paragraphs)


def scan_comments(package, part, extension, anchors, document):
    extended = {}
    if extension is not None:
        for element in package.xml(extension).iter(W15 + "commentEx"):
            para_id = element.get(W15 + "paraId", "").upper()
            if not para_id or para_id in extended:
                raise ValueError("missing or duplicate extended comment paragraph ID")
            extended[para_id] = element
    comments = {}
    ids_by_para = {}
    if part is not None:
        root = package.xml(part)
        if word_name(root) != "comments":
            raise ValueError(f"invalid comments part {part}")
        for element in root:
            if word_name(element) != "comment":
                continue
            identifier = attr(element, "id")
            if identifier is None or identifier in comments:
                raise ValueError("missing or duplicate comment ID")
            paragraphs = [node for node in element.iter() if word_name(node) == "p"]
            para_id = paragraphs[-1].get(W14 + "paraId", "").upper() if paragraphs else ""
            if para_id and para_id in ids_by_para:
                raise ValueError("duplicate comment paragraph ID")
            if para_id:
                ids_by_para[para_id] = identifier
            comments[identifier] = (para_id, extended.get(para_id))
    if extended.keys() - ids_by_para.keys():
        raise ValueError("extended comment metadata has a missing comment paragraph")

    roots = {}

    def thread_root(identifier):
        seen = set()
        while identifier not in roots:
            if identifier in seen:
                raise ValueError("cyclic comment thread")
            seen.add(identifier)
            para_id, metadata = comments[identifier]
            parent = metadata.get(W15 + "paraIdParent", "").upper() if metadata is not None else ""
            if not parent:
                roots[identifier] = identifier
                break
            if parent not in ids_by_para:
                raise ValueError(f"comment paragraph {para_id} has a missing thread parent")
            identifier = ids_by_para[parent]
        root = roots[identifier]
        roots.update(dict.fromkeys(seen, root))
        return root

    grouped = {}
    for identifier in comments:
        grouped.setdefault(thread_root(identifier), []).append(identifier)
    findings = []
    threads = []
    for identifier, members in grouped.items():
        _, metadata = comments[identifier]
        resolved = metadata is not None and enabled(metadata.get(W15 + "done", "0"))
        positions = anchors.get(identifier) or [where for member in members for where in anchors.get(member, [])]
        where = positions[0] if positions else location(part or document, None)
        threads.append({"id": identifier, "resolved": resolved, "comments": len(members), "location": where})
        if not resolved:
            findings.append({"code": "open-comment-thread", "location": where, "comment_id": identifier})
    for identifier in (key for key in anchors if key not in comments):
        for where in anchors[identifier]:
            findings.append({"code": "missing-comment-part-entry", "location": where, "comment_id": identifier})
    return threads, findings


def inspect(path, markers):
    with ZipFile(path) as archive:
        package = Package(archive)
        document = only_target(package.relationships(), "officeDocument", required=True)
        document_root = package.xml(document)
        if word_name(document_root) != "document":
            raise ValueError("main package part is not a Word document")
        relationships = package.relationships(document)
        settings = only_target(relationships, "settings")
        track = word_child(package.xml(settings), "trackRevisions") if settings else None
        findings, counts, anchors = [], {}, {}
        parts = dict.fromkeys(target for kind, target in relationships if kind in STORIES)
        for part in [document, *parts]:
            root = document_root if part == document else package.xml(part)
            if word_name(root) not in {"document", "hdr", "ftr", "footnotes", "endnotes"}:
                raise ValueError(f"unexpected Word story part {part}")
            issues, counts[part] = scan_story(part, root, markers, anchors)
            findings.extend(issues)
        threads, issues = scan_comments(
            package, only_target(relationships, "comments"),
            only_target(relationships, "commentsExtended"), anchors, document,
        )
        findings.extend(issues)
    return {
        "schema_version": 1,
        "tracked_changes_enabled": track is not None and enabled(attr(track, "val")),
        "paragraphs_by_part": counts,
        "comment_threads": threads,
        "findings": findings,
    }


def markdown(report):
    threads = len(report["comment_threads"])
    lines = [
        "# Word handoff report", "", f"Inspected {sum(report['paragraphs_by_part'].values())} paragraphs.",
        f"Track Changes is {'on' if report['tracked_changes_enabled'] else 'off'}.",
        f"Found {threads} comment {'thread' if threads == 1 else 'threads'}.", "", "## Findings", "",
    ]
    if not report["findings"]:
        lines.append("No findings in the inspected review state.")
    for item in report["findings"]:
        where = item["location"]
        place = f"`{where['part']}`"
        if where["paragraph"] is not None:
            place += f" paragraph {where['paragraph']}"
        item_detail = item.get("kind", item.get("comment_id", item.get("marker")))
        detail = f" ({item_detail})" if item_detail is not None else ""
        lines.append(f"- {place} · `{item['code']}`{detail}")
    return "\n".join(lines)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, metavar="DOCUMENT.docx")
    parser.add_argument("--format", choices=("markdown", "json"), default="markdown")
    parser.add_argument("--require-clean", action="store_true", help="exit 1 when review findings remain")
    parser.add_argument("--marker", action="append", default=[], help="add a case-insensitive literal placeholder")
    args = parser.parse_args(argv)
    if any(not marker.strip() for marker in args.marker):
        parser.error("--marker must contain a non-space character")
    alternatives = [DEFAULT_MARKERS.pattern, *[re.escape(marker) for marker in args.marker]]
    markers = re.compile("|".join(alternatives), re.IGNORECASE)
    try:
        report = inspect(args.input, markers)
    except (OSError, ValueError, ET.ParseError, BadZipFile, RuntimeError, ZlibError) as exc:
        print(f"Word inspection failed: {exc}", file=sys.stderr)
        return 2
    print(json.dumps(report, indent=2) if args.format == "json" else markdown(report))
    return int(args.require_clean and bool(report["findings"]))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
