"""Offline tests for zotero_docx_cite.py. No Zotero or Word needed.

Run from the repository root:  python3 -m unittest discover tests
"""
import html
import pathlib
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from xml.dom import minidom

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILL = os.path.join(ROOT, "skills", "zotero-cite")
TOOL = os.path.join(SKILL, "zotero_docx_cite.py")
GUIDE = os.path.join(ROOT, "docs", "zotero-claude-mcp-guide.html")

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
DOCUMENT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    "<w:document %s><w:body>"
    # one sentence split over three runs, the middle one bold
    '<w:p><w:r><w:t xml:space="preserve">Errors in </w:t></w:r>'
    "<w:r><w:rPr><w:b/></w:rPr><w:t>cell segmentation</w:t></w:r>"
    '<w:r><w:t xml:space="preserve"> confound analysis. Tom &amp; Jerry agree.</w:t></w:r></w:p>'
    # a marker split across two runs
    '<w:p><w:r><w:t xml:space="preserve">Typed marker [@AAAA</w:t></w:r><w:r><w:t>1111; @BBBB2222] here.</w:t></w:r></w:p>'
    "<w:p><w:r><w:t>Twice twice.</w:t></w:r></w:p>"
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
    "</w:body></w:document>" % W
)
CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    "</Types>"
)
RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    "</Relationships>"
)


def item(key, family, year):
    return {"id": "http://zotero.org/users/1/items/" + key, "type": "article-journal",
            "title": "Paper " + key, "author": [{"family": family, "given": "A."}],
            "issued": {"date-parts": [[year]]}}


ITEMS = {"AAAA1111": item("AAAA1111", "Alpha", 2001), "BBBB2222": item("BBBB2222", "Beta", 2002),
         "CCCC3333": item("CCCC3333", "Gamma", 2003)}


class DocxCiteTest(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.docx = os.path.join(self.dir.name, "paper.docx")
        with zipfile.ZipFile(self.docx, "w") as z:
            z.writestr("[Content_Types].xml", CONTENT_TYPES)
            z.writestr("_rels/.rels", RELS)
            z.writestr("word/document.xml", DOCUMENT)
        self.items = os.path.join(self.dir.name, "items.json")
        with open(self.items, "w") as f:
            json.dump(ITEMS, f)
        self.original = pathlib.Path(self.docx).read_bytes()

    def tearDown(self):
        self.dir.cleanup()

    def run_tool(self, *args):
        return subprocess.run([sys.executable, TOOL, self.docx, "--items-file", self.items, *args],
                              capture_output=True, text=True)

    def read(self, name="paper.cited.docx"):
        with zipfile.ZipFile(os.path.join(self.dir.name, name)) as z:
            parts = {n: z.read(n).decode("utf-8") for n in z.namelist()}
        for content in parts.values():
            minidom.parseString(content)  # every part must stay well-formed XML
        return parts

    @staticmethod
    def citations(document):
        codes = [html.unescape(c) for c in re.findall(r"<w:instrText[^>]*>(.*?)</w:instrText>", document, re.S)]
        return [[i["uris"][0][-8:] for i in json.loads(c.split("CSL_CITATION ", 1)[1])["citationItems"]]
                for c in codes if "CSL_CITATION" in c]

    def test_phrase_across_runs_and_markers(self):
        r = self.run_tool("--after", "in cell segmentation confound", "--keys", "CCCC3333", "--style", "nature")
        self.assertEqual(r.returncode, 0, r.stderr)
        parts = self.read()
        doc = parts["word/document.xml"]
        self.assertEqual(self.citations(doc), [["CCCC3333"], ["AAAA1111", "BBBB2222"]])
        self.assertIn("<w:b/>", doc)                         # formatting kept
        self.assertIn("Tom &amp; Jerry", doc)                # escaping kept
        self.assertNotIn("[@", re.sub(r"<w:instrText.*?</w:instrText>", "", doc, flags=re.S))
        self.assertEqual(doc.count("ZOTERO_BIBL"), 1)        # reference list added
        self.assertLess(doc.index("ZOTERO_BIBL"), doc.index("<w:sectPr"))
        self.assertIn("ZOTERO_PREF_1", parts["docProps/custom.xml"])
        self.assertIn("styles/nature", parts["docProps/custom.xml"])
        self.assertIn("docProps/custom.xml", parts["[Content_Types].xml"])
        self.assertIn("docProps/custom.xml", parts["_rels/.rels"])
        self.assertEqual(pathlib.Path(self.docx).read_bytes(), self.original)  # original untouched

    def test_occurrence(self):
        r = self.run_tool("--after", "wice", "--keys", "AAAA1111", "--occurrence", "2", "--no-bibliography")
        self.assertEqual(r.returncode, 0, r.stderr)
        doc = self.read()["word/document.xml"]
        self.assertIn(["AAAA1111"], self.citations(doc))
        self.assertNotIn("ZOTERO_BIBL", doc)

    def test_refuses_and_writes_nothing(self):
        for args in (["--after", "no such words", "--keys", "AAAA1111"],   # phrase missing
                     ["--after", "wice", "--keys", "AAAA1111"],            # phrase ambiguous
                     ["--after", "Twice", "--keys", "ZZZZ9999"],           # key not in library
                     ["--after", "Twice", "--keys", "short"]):             # not a key
            r = self.run_tool(*args)
            self.assertEqual(r.returncode, 2, args)
            self.assertIn("Nothing was written", r.stderr)
            self.assertFalse(os.path.exists(os.path.join(self.dir.name, "paper.cited.docx")))

    def test_in_place_makes_backup(self):
        r = self.run_tool("--after", "Twice", "--keys", "AAAA1111", "--in-place")
        self.assertEqual(r.returncode, 0, r.stderr)
        backups = [n for n in os.listdir(self.dir.name) if ".backup-" in n]
        self.assertEqual(len(backups), 1)
        self.assertEqual(pathlib.Path(self.dir.name, backups[0]).read_bytes(), self.original)
        self.assertIn(["AAAA1111"], self.citations(self.read("paper.docx")["word/document.xml"]))


class GuideInSyncTest(unittest.TestCase):
    """The setup guide embeds copies of the skill files; they must match the real ones."""

    def test_embedded_files_match(self):
        guide = pathlib.Path(GUIDE).read_text(encoding="utf-8")
        for name in ("SKILL.md", "zotero_docx_cite.py", "zotero-word.lua"):
            m = re.search(r'<script type="text/plain" id="file-%s">\n(.*?)</script>' % re.escape(name), guide, re.S)
            self.assertIsNotNone(m, name)
            self.assertEqual(m.group(1), pathlib.Path(SKILL, name).read_text(encoding="utf-8"), name)


if __name__ == "__main__":
    unittest.main()
