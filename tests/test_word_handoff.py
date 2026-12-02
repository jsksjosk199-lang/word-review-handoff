import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "examples" / "partner-briefing.docx"
SCRIPTS = ROOT / "skills" / "word-review-handoff" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import word_handoff as handoff


class WordHandoffTests(unittest.TestCase):
    def test_actual_docx_and_exact_localization(self):
        report = handoff.inspect(DEMO, handoff.DEFAULT_MARKERS)
        records = [(item["code"], item["location"]["part"], item["location"]["paragraph"])
                   for item in report["findings"]]
        self.assertEqual(records, [
            ("tracked-revision", "word/document.xml", 4), ("text-placeholder", "word/document.xml", 3),
            ("text-placeholder", "word/footer1.xml", 1), ("open-comment-thread", "word/document.xml", 2),
        ])

    def test_clean_gate_and_data_minimization(self):
        source = DEMO.read_bytes()
        inventory = self.run_cli(DEMO)
        self.assertEqual(inventory.returncode, 0, inventory.stderr)
        self.assertEqual(len(json.loads(inventory.stdout)["findings"]), 4)
        gated = self.run_cli(DEMO, "--require-clean", "--marker", "next week")
        self.assertEqual(gated.returncode, 1, gated.stderr)
        self.assertEqual(len(json.loads(gated.stdout)["findings"]), 5)
        self.assertNotIn("Invitations go out", gated.stdout)
        self.assertNotIn("Confirm this point", gated.stdout)
        self.assertEqual(DEMO.read_bytes(), source)

    def test_done_thread_rolls_up_replies(self):
        wp = "{" + handoff.WORD[0] + "}"
        with tempfile.TemporaryDirectory() as folder, ZipFile(DEMO) as source:
            comments = ET.fromstring(source.read("word/comments.xml"))
            original = comments[0]
            original.find(wp + "p").set(handoff.W14 + "paraId", "A0000001")
            reply = ET.SubElement(comments, wp + "comment", {wp + "id": "7", wp + "author": "Demo Reply"})
            ET.SubElement(reply, wp + "p", {handoff.W14 + "paraId": "B0000002"})
            extension = ET.Element(handoff.W15 + "commentsEx")
            ET.SubElement(extension, handoff.W15 + "commentEx", {
                handoff.W15 + "paraId": "A0000001", handoff.W15 + "done": "1",
            })
            ET.SubElement(extension, handoff.W15 + "commentEx", {
                handoff.W15 + "paraId": "B0000002", handoff.W15 + "paraIdParent": "A0000001",
            })
            rel_path = "word/_rels/document.xml.rels"
            relationships = ET.fromstring(source.read(rel_path))
            ET.SubElement(relationships, handoff.PKG_REL, {
                "Id": "rIdExtendedComments", "Target": "commentsExtended.xml",
                "Type": "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
            })
            types = ET.fromstring(source.read("[Content_Types].xml"))
            ET.SubElement(types, "{http://schemas.openxmlformats.org/package/2006/content-types}Override", {
                "PartName": "/word/commentsExtended.xml",
                "ContentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
            })
            modified = Path(folder) / "resolved.docx"
            replacements = {"word/comments.xml": comments, rel_path: relationships, "[Content_Types].xml": types}
            with ZipFile(modified, "w") as dest:
                for part in source.namelist():
                    dest.writestr(part, ET.tostring(replacements[part]) if part in replacements else source.read(part))
                dest.writestr("word/commentsExtended.xml", ET.tostring(extension))
            report = handoff.inspect(modified, handoff.DEFAULT_MARKERS)
            self.assertEqual(len(report["comment_threads"]), 1)
            thread = report["comment_threads"][0]
            self.assertTrue(thread["resolved"])
            self.assertEqual(thread["comments"], 2)
            self.assertEqual(thread["location"]["paragraph"], 2)
            self.assertNotIn("open-comment-thread", [item["code"] for item in report["findings"]])

    def test_invalid_input_is_an_error(self):
        result = self.run_cli(ROOT / "README.md", "--require-clean")
        self.assertEqual(result.returncode, 2)
        self.assertIn("Word inspection failed", result.stderr)

    def test_block_content_control_and_deleted_draft_text(self):
        root = ET.fromstring(f"""<w:document xmlns:w="{handoff.WORD[0]}"><w:body>
          <w:p><w:r><w:t>Before.</w:t></w:r></w:p>
          <w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent>
            <w:p><w:r><w:t>Placeholder content.</w:t></w:r></w:p>
          </w:sdtContent></w:sdt>
          <w:p><w:del><w:r><w:delText>TODO</w:delText></w:r></w:del></w:p>
        </w:body></w:document>""")
        findings, count = handoff.scan_story("word/document.xml", root, handoff.DEFAULT_MARKERS, {})
        self.assertEqual(count, 3)
        self.assertEqual([(f["code"], f["location"]["paragraph"]) for f in findings], [
            ("content-control-placeholder", 2), ("tracked-revision", 3),
        ])

    def run_cli(self, path, *flags):
        return subprocess.run([sys.executable, str(SCRIPTS / "word_handoff.py"), str(path), "--format", "json", *flags],
                              capture_output=True, text=True, encoding="utf-8")


if __name__ == "__main__":
    unittest.main()
