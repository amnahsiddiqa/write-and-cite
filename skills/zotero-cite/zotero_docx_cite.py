#!/usr/bin/env python3
"""Insert live Zotero citations into an existing Word document (.docx).

The document keeps its formatting, comments and tracked changes: only the run
that receives a citation is touched. The citations are the same fields the
Zotero Word plugin writes, so after one click on Refresh in Word's Zotero tab
they are ordinary Zotero citations.

Two ways to say where a citation goes (they can be combined):

  1. After a phrase:
       zotero_docx_cite.py paper.docx --after "confound downstream analysis" --keys FHV3UR4B
       (repeat --after/--keys pairs for more citations; KEY1,KEY2 cites several papers together)

  2. Markers typed in the document itself:
       [@FHV3UR4B]   or   [@FHV3UR4B; @S6YHMYRV]
       A paragraph containing only [@bibliography] marks where the reference list goes.

By default the result is written to a new file, paper.cited.docx, and the
original is left untouched. Nothing is written if any phrase or key is wrong.

Needs Python 3.8+ (standard library only) and Zotero running with its local
API enabled. Covers the personal library and the document body (not footnotes,
headers or text boxes).
"""
import argparse
import html
import json
import os
import random
import re
import shutil
import string
import sys
import time
import urllib.error
import urllib.request
import zipfile

API = "http://localhost:23119/api/users/0/items/"
KEY = r"[A-Z0-9]{8}"
MARKER_RE = re.compile(r"\[@(%s(?:\s*;\s*@%s)*)\]" % (KEY, KEY))
BIB_MARKER = "[@bibliography]"
PARA_RE = re.compile(r"<w:p(?: [^>]*)?>(?:(?!<w:p[ >]).)*?</w:p>", re.S)
TEXT_RE = re.compile(r"<w:t(?: [^>]*)?>(.*?)</w:t>", re.S)
RUN_OPEN_RE = re.compile(r"<w:r(?: [^>]*)?>")
RPR_RE = re.compile(r"<w:rPr>.*?</w:rPr>", re.S)
BIB_CODE = ' ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY '
CUSTOM_PART = "docProps/custom.xml"
CUSTOM_TYPE = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
CUSTOM_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"


class Problem(Exception):
    """A reason to stop before writing anything."""


def xml(text):
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def t_element(text):
    return '<w:t xml:space="preserve">' + xml(text) + "</w:t>"


# ---------------------------------------------------------------- Zotero

def load_items(keys, items_file=None):
    """Return {key: CSL item}. Raises Problem listing every key Zotero lacks."""
    offline = None
    if items_file:
        with open(items_file) as f:
            offline = json.load(f)
    found, missing = {}, []
    for key in keys:
        if offline is not None:
            item = offline.get(key)
        else:
            try:
                with urllib.request.urlopen(API + key + "?format=csljson", timeout=20) as r:
                    data = json.load(r)
                item = data[0] if isinstance(data, list) and data else None
            except urllib.error.HTTPError:
                item = None
            except OSError as e:
                raise Problem(
                    "Cannot reach Zotero (%s). Open Zotero and tick Settings > Advanced > "
                    '"Allow other applications on this computer to communicate with Zotero".' % e)
        if item:
            found[key] = item
        else:
            missing.append(key)
    if missing:
        raise Problem("Not in the Zotero library: " + ", ".join(missing))
    return found


def placeholder(items):
    """Text shown until Zotero's Refresh replaces it, e.g. (Querec et al., 2006)."""
    parts = []
    for item in items:
        people = item.get("author") or item.get("editor") or []
        if not people:
            name = (item.get("title") or "Untitled")[:30]
        else:
            name = people[0].get("family") or people[0].get("literal") or "Anon"
            if len(people) == 2:
                name += " & " + (people[1].get("family") or people[1].get("literal") or "")
            elif len(people) > 2:
                name += " et al."
        try:
            year = str(item["issued"]["date-parts"][0][0])
        except (KeyError, IndexError, TypeError):
            year = "n.d."
        parts.append("%s, %s" % (name, year))
    return "(" + "; ".join(parts) + ")"


def field(code, result_text, rpr=""):
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve">' + xml(code) + "</w:instrText></w:r>"
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r>" + rpr + t_element(result_text) + "</w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def citation_field(keys, items, rpr=""):
    cited = [items[k] for k in keys]
    text = placeholder(cited)
    code = " ADDIN ZOTERO_ITEM CSL_CITATION " + json.dumps({
        "citationID": "".join(random.choices(string.ascii_letters + string.digits, k=8)),
        "properties": {"formattedCitation": text, "plainCitation": text, "noteIndex": 0},
        "citationItems": [{"id": it["id"], "uris": [it["id"]], "itemData": it} for it in cited],
        "schema": "https://github.com/citation-style-language/schema/raw/master/csl-citation.json",
    }, ensure_ascii=False) + " "
    return field(code, text, rpr)


# ---------------------------------------------------------------- paragraphs

def segments(par):
    """The visible text pieces of a paragraph: (match, start, end, text), offsets in its plain text."""
    out, pos = [], 0
    for m in TEXT_RE.finditer(par):
        text = html.unescape(m.group(1))
        out.append((m, pos, pos + len(text), text))
        pos += len(text)
    return out


def plain(par):
    return "".join(s[3] for s in segments(par))


def splice(par, start, end, make_field):
    """Remove plain-text [start, end) from the paragraph and put a field at start."""
    segs = segments(par)
    if not segs:
        raise Problem("Paragraph has no text to attach a citation to.")
    if start == end:  # insert only: attach to the run that ends the phrase
        host = next((i for i, s in enumerate(segs) if s[1] < start <= s[2]), 0)
    else:
        host = next(i for i, s in enumerate(segs) if s[1] <= start < s[2])
    edits = []  # (from, to, replacement) on the paragraph string
    for i, (m, s0, s1, text) in enumerate(segs):
        if i == host:
            left, right = text[:start - s0], text[max(min(end, s1) - s0, start - s0):]
            run_start = [r.start() for r in RUN_OPEN_RE.finditer(par, 0, m.start())][-1]
            rpr = RPR_RE.search(par, run_start, m.start())
            rpr = rpr.group(0) if rpr else ""
            edits.append((m.start(), m.end(),
                          t_element(left) + "</w:r>" + make_field(rpr) + "<w:r>" + rpr + t_element(right)))
        elif s0 < end and s1 > start:  # another piece of the removed span
            kept = text[:max(start - s0, 0)] + text[max(end - s0, 0):]
            edits.append((m.start(), m.end(), t_element(kept)))
    for a, b, new in sorted(edits, reverse=True):
        par = par[:a] + new + par[b:]
    return par


def needs_space(text, pos):
    return pos > 0 and not text[pos - 1].isspace() and text[pos - 1] not in "([{"


# ---------------------------------------------------------------- document

def process(doc, phrases, items_file, space, bibliography):
    """Return (new document.xml, report lines)."""
    paras = [(m.start(), m.end()) for m in PARA_RE.finditer(doc)]
    texts = [plain(doc[a:b]) for a, b in paras]

    # Work out every job before changing anything.
    problems, jobs, keys = [], {}, []   # jobs: paragraph index -> [(phrase or None, keys)]
    for phrase, phrase_keys, occurrence in phrases:
        hits = [(i, m.start()) for i, t in enumerate(texts) for m in re.finditer(re.escape(phrase), t)]
        if not hits:
            problems.append('Phrase not found in one paragraph of the document body: "%s"' % phrase)
        elif len(hits) > 1 and occurrence is None:
            problems.append('Phrase appears %d times, give more of the sentence or use --occurrence: "%s"'
                            % (len(hits), phrase))
        elif occurrence is not None and not 1 <= occurrence <= len(hits):
            problems.append('Phrase appears %d times, --occurrence %d does not exist: "%s"'
                            % (len(hits), occurrence, phrase))
        else:
            i, at = hits[(occurrence or 1) - 1]
            jobs.setdefault(i, []).append((at + len(phrase), phrase_keys))
            keys += phrase_keys
    marker_count = 0
    for i, t in enumerate(texts):
        for m in MARKER_RE.finditer(t):
            marker_count += 1
            keys += re.findall(KEY, m.group(1))
    if problems:
        raise Problem("\n".join(problems))
    if not keys:
        raise Problem("Nothing to do: no --after/--keys given and no [@KEY] markers in the document.")
    items = load_items(sorted(set(keys)), items_file)

    report, out, last = [], [], 0
    bib_done = "ZOTERO_BIBL" in doc
    for i, (a, b) in enumerate(paras):
        par = doc[a:b]
        if texts[i].strip() == BIB_MARKER:
            if bibliography and not bib_done:
                par = bibliography_paragraph()
                bib_done = True
                report.append("Reference list placed at the [@bibliography] marker.")
        else:
            # Phrase insertions, last first so earlier offsets stay valid.
            for at, phrase_keys in sorted(jobs.get(i, []), reverse=True):
                lead = " " if space and needs_space(texts[i], at) else ""
                par = splice(par, at, at,
                             lambda rpr, k=phrase_keys, lead=lead:
                             ("<w:r>" + rpr + t_element(lead) + "</w:r>" if lead else "")
                             + citation_field(k, items, rpr))
            # Markers, one at a time because each changes the paragraph.
            while True:
                m = MARKER_RE.search(plain(par))
                if not m:
                    break
                marker_keys = re.findall(KEY, m.group(1))
                par = splice(par, m.start(), m.end(),
                             lambda rpr, k=marker_keys: citation_field(k, items, rpr))
        out.append(doc[last:a] + par)
        last = b
    out.append(doc[last:])
    doc = "".join(out)

    n = len(phrases) + marker_count
    report.insert(0, "%d citation%s inserted (%d paper%s)."
                  % (n, "" if n == 1 else "s", len(items), "" if len(items) == 1 else "s"))
    if bibliography and not bib_done:
        doc = append_bibliography(doc)
        report.append("Reference list added at the end of the document.")
    elif not bibliography and not bib_done:
        report.append("No reference list added (--no-bibliography).")
    return doc, report


def bibliography_paragraph():
    return "<w:p>" + field(BIB_CODE, "Click Refresh in the Zotero tab to build the reference list.") + "</w:p>"


def append_bibliography(doc):
    at = doc.rfind("<w:sectPr")
    body_end = doc.rfind("</w:body>")
    if at == -1 or doc.rfind("</w:p>", 0, body_end) > at:  # no body-level section settings at the end
        at = body_end
    return doc[:at] + bibliography_paragraph() + doc[at:]


def add_style_preference(parts, style):
    """Record the citation style so Zotero does not have to ask. Skipped if the document has one."""
    custom = parts.get(CUSTOM_PART, b"").decode("utf-8")
    if "ZOTERO_PREF" in custom:
        return False
    if "/" not in style:
        style = "http://www.zotero.org/styles/" + style
    session = "".join(random.choices(string.ascii_letters + string.digits, k=8))
    value = ('<data data-version="3" zotero-version="7.0"><session id="%s"/><style id="%s" locale="en-US" '
             'hasBibliography="1" bibliographyStyleHasBeenSet="0"/><prefs><pref name="fieldType" '
             'value="Field"/></prefs></data>' % (session, style))
    prop = ('<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="%d" name="ZOTERO_PREF_1">'
            "<vt:lpwstr>" + xml(value) + "</vt:lpwstr></property>")
    if custom:
        pid = max([int(p) for p in re.findall(r'pid="(\d+)"', custom)] + [1]) + 1
        if "xmlns:vt=" not in custom:
            prop = prop.replace("<vt:lpwstr>", '<vt:lpwstr xmlns:vt="http://schemas.openxmlformats.org/'
                                'officeDocument/2006/docPropsVTypes">')
        if re.search(r"<Properties[^>]*/>", custom):
            custom = re.sub(r"<Properties([^>]*)/>", lambda m: "<Properties%s>%s</Properties>"
                            % (m.group(1), prop % pid), custom, count=1)
        else:
            custom = custom.replace("</Properties>", prop % pid + "</Properties>")
    else:
        custom = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
                  'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                  + prop % 2 + "</Properties>")
        types = parts["[Content_Types].xml"].decode("utf-8")
        if CUSTOM_PART not in types:
            types = types.replace("</Types>", '<Override PartName="/%s" ContentType="%s"/></Types>'
                                  % (CUSTOM_PART, CUSTOM_TYPE))
            parts["[Content_Types].xml"] = types.encode("utf-8")
        rels = parts["_rels/.rels"].decode("utf-8")
        if CUSTOM_REL not in rels:
            rels = rels.replace("</Relationships>", '<Relationship Id="rIdZoteroCite" Type="%s" Target="%s"/>'
                                "</Relationships>" % (CUSTOM_REL, CUSTOM_PART))
            parts["_rels/.rels"] = rels.encode("utf-8")
    parts[CUSTOM_PART] = custom.encode("utf-8")
    return True


def open_in_word(path):
    folder, name = os.path.split(os.path.abspath(path))
    return any(os.path.exists(os.path.join(folder, lock)) for lock in ("~$" + name, "~$" + name[2:]))


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx", help="the Word document")
    ap.add_argument("--after", action="append", default=[], metavar="PHRASE",
                    help="exact words from the document; the citation goes right after them")
    ap.add_argument("--keys", action="append", default=[], metavar="KEY[,KEY]",
                    help="Zotero item key(s) for the --after in the same position")
    ap.add_argument("--occurrence", action="append", type=int, default=[], metavar="N",
                    help="which match to use when the phrase appears more than once (one per --after, or none)")
    ap.add_argument("--style", metavar="STYLE",
                    help="citation style for a document that has none yet, e.g. nature or apa")
    ap.add_argument("--no-space", action="store_true",
                    help="do not put a space before the citation (for superscript styles such as nature)")
    ap.add_argument("--no-bibliography", action="store_true", help="do not add a reference list")
    ap.add_argument("-o", "--output", help="where to write the result (default: NAME.cited.docx)")
    ap.add_argument("--in-place", action="store_true",
                    help="change the document itself; a dated backup copy is made first")
    ap.add_argument("--items-file", help=argparse.SUPPRESS)  # offline testing: {key: CSL item}
    a = ap.parse_args(argv)

    try:
        if len(a.after) != len(a.keys):
            raise Problem("Give one --keys for every --after.")
        if a.occurrence and len(a.occurrence) != len(a.after):
            raise Problem("Give --occurrence for every --after, or for none.")
        if not zipfile.is_zipfile(a.docx):
            raise Problem("Not a .docx file: " + a.docx)
        phrases = []
        for i, (phrase, keys) in enumerate(zip(a.after, a.keys)):
            keys = [k.strip().lstrip("@") for k in keys.split(",") if k.strip()]
            bad = [k for k in keys if not re.fullmatch(KEY, k)]
            if bad or not keys:
                raise Problem("Not a Zotero item key (8 letters/digits): " + ", ".join(bad or ["(none)"]))
            phrases.append((phrase, keys, a.occurrence[i] if a.occurrence else None))
        if a.in_place and a.output:
            raise Problem("Use either --in-place or --output, not both.")
        if a.in_place and open_in_word(a.docx):
            raise Problem("The document is open in Word. Close it first, or leave out --in-place "
                          "to write a separate .cited.docx copy.")

        with zipfile.ZipFile(a.docx) as z:
            infos = z.infolist()
            parts = {i.filename: z.read(i.filename) for i in infos}
        if "word/document.xml" not in parts:
            raise Problem("No word/document.xml in " + a.docx)
        doc, report = process(parts["word/document.xml"].decode("utf-8"), phrases,
                              a.items_file, not a.no_space, not a.no_bibliography)
        parts["word/document.xml"] = doc.encode("utf-8")
        if a.style and add_style_preference(parts, a.style):
            report.append("Citation style set to %s." % a.style)
        elif a.style:
            report.append("The document already has a Zotero style; --style ignored.")
    except Problem as e:
        print("Nothing was written.\n" + str(e), file=sys.stderr)
        return 2

    if a.in_place:
        stem, ext = os.path.splitext(a.docx)
        backup = "%s.backup-%s%s" % (stem, time.strftime("%Y%m%d-%H%M%S"), ext)
        shutil.copy2(a.docx, backup)
        target = a.docx
        report.append("Backup of the original: " + backup)
    else:
        target = a.output or os.path.splitext(a.docx)[0] + ".cited.docx"
    tmp = target + ".tmp"
    names = [i.filename for i in infos] + [n for n in parts if n not in {i.filename for i in infos}]
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name in names:
            z.writestr(name, parts[name])
    os.replace(tmp, target)
    print("\n".join(report))
    print("Written: " + target)
    print("Next: open it in Word and click Refresh in the Zotero tab.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
