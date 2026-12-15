---
name: zotero-cite
description: Put live, editable Zotero citations into Word documents. Inserts citations into an existing .docx manuscript, or writes new text and converts it to a Word file, citing only papers found in the user's Zotero library. Also adds papers to Zotero by DOI or PubMed ID. Use when the user asks to cite from Zotero, add an inline citation, add a citation to a Word document or manuscript, add a paper to Zotero, or make a Word document with Zotero citations.
---

# Zotero citations in Word

Find or add papers in the user's Zotero library and cite them by Zotero item key, so that the citations in Word are real Zotero citations. There are two routes; pick by what the user has:

- **The user has a Word document already** (a manuscript, a draft): insert the citations into it. Go to step 2A.
- **The user wants new text written**: write a Markdown draft and convert it to a new Word file. Go to step 2B.

Files of this skill, all in `~/.claude/skills/zotero-cite/`:

- `SKILL.md` (this file)
- `zotero_docx_cite.py` (inserts citations into an existing .docx, step 2A)
- `zotero-word.lua` (converts a Markdown draft to .docx, step 2B)

Work in the user's current folder.

## Rules

- Cite only with the 8-character Zotero item key of a paper you found in the library, written as `[@KEY]` or `[@KEY1; @KEY2]`. Never write a reference, author list, year or DOI from memory, and never guess a key.
- The only change you may make to the Zotero library is adding a paper from a DOI or PubMed ID the user gave you or approved. The Zotero connector also has tools that edit, merge, move and delete. Do not use them unless the user asks for that specific change.
- If a claim needs a paper that is not in the library, say which paper is missing and ask for its DOI. Do not add papers on your own initiative.
- Base what you write about a paper on its abstract or full text in Zotero, not on memory.

## Before you start

Zotero must be running with its local API enabled. Check:

```bash
curl -s -m 5 -o /dev/null -w "%{http_code}\n" 'http://localhost:23119/api/users/0/items?limit=1'
```

It must print `200`. Otherwise ask the user to open Zotero and tick Settings > Advanced > "Allow other applications on this computer to communicate with Zotero".

## 1. Find and add papers

Use the Zotero connector's tools:

- Find: `zotero_search_items` with a short query such as `Querec 2006`. Note the "Item Key" of each paper you will cite.
- Add (only when asked): `zotero_add_item` with `source` set to the DOI or PubMed ID, `if_exists: "skip"` and `attach_mode: "none"`; add `collections` if the user named one. Show the user the title and authors it returns, so a wrong DOI is caught.

If the Zotero tools are missing or still connecting, wait a few seconds and try again. If they stay unavailable, use the command line, which does the same:

```bash
ZOTERO_LOCAL=true zotero-cli search "Querec 2006"
ZOTERO_LOCAL=true zotero-cli add doi 10.xxxx/xxxxx --attach-mode none --if-exists skip
```

## 2A. Cite in an existing Word document

```bash
python3 "$HOME/.claude/skills/zotero-cite/zotero_docx_cite.py" manuscript.docx \
  --after "exact words from the document" --keys KEY1 \
  --after "another phrase" --keys KEY2,KEY3
```

- Each citation goes right after its `--after` phrase. Copy the phrase exactly from the document and make it long enough to appear only once; otherwise the tool stops and says so. `KEY1,KEY2` cites several papers in one citation.
- The result is a new file, `manuscript.cited.docx`. The original is not changed, and formatting, comments and tracked changes are kept. Nothing is written if any phrase or key is wrong.
- A reference list is added at the end if the document has none. To place it, the user can type a paragraph containing only `[@bibliography]`.
- For a document with no Zotero citations yet, add `--style nature` (or `apa`, etc.) so Zotero does not have to ask. For superscript styles such as nature, also add `--no-space`.
- The user can also type markers such as `[@KEY]` or `[@KEY1; @KEY2]` in the document themselves; the tool converts every marker it finds.
- Use `--in-place` only if the user asks to change the document itself. It makes a dated backup first and refuses while the document is open in Word.
- Only the document body is covered (including tables), not footnotes, headers or text boxes.

Then go to step 4.

## 2B. Write a new draft

Write in Markdown, by default in `draft.md`, citing by item key. End the document with:

```markdown
# References

::: {#refs}
:::
```

To add a citation to existing text, insert `[@KEY]` at the place the user named and leave the rest unchanged.

## 3. Convert the draft to Word (route 2B only)

```bash
pandoc draft.md --csl "$HOME/Zotero/styles/nature.csl" \
  --lua-filter "$HOME/.claude/skills/zotero-cite/zotero-word.lua" \
  -o Xmanuscript.docx
```

- Do not add `--citeproc`; the converter formats the citations itself.
- For another citation style, swap the `.csl` file (installed styles are in `~/Zotero/styles`). The converter tells Zotero the matching style automatically.
- Use the output file name the user asked for; `Xmanuscript.docx` is only the default.
- Needs pandoc 3.1.1 or newer. If it is missing, ask the user, then `brew install pandoc`.

## 4. Check and hand over

- Route 2B: the conversion must show no "NOT IN ZOTERO" or "citation ... not found" lines. Each one is a key that does not exist in the library: fix it and convert again.
- Give the user a short list of "key = first author, year, short title" for the papers cited, because the keys are not readable on their own.
- Tell the user to open the new Word file and click Refresh in the Zotero tab. After that the citations are ordinary Zotero citations. Before Refresh, route 2A shows a rough "(Author, Year)" placeholder.

## Limits

- Route 2B creates a new Word file from the draft each time. To add to an existing manuscript, use route 2A instead.
- Route 2A cannot see changes the user has not saved yet. Ask them to save the document in Word first.
- Only the personal Zotero library is covered, not group libraries.
