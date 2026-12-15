# WriteAndCite

WriteAndCite is a Claude Code skill (named `zotero-cite`) that inserts **live, editable Zotero in-text citations into Word documents**.

Claude searches your Zotero library, adds new references by DOI, and inserts in-text citations and a reference list into a `.docx`. They are the same fields Zotero's own Word plugin writes, so after one click on **Refresh** in Word's Zotero tab you can edit and restyle them like any Zotero citation.

Claude never types a reference from memory. It cites a paper by its Zotero key, and a wrong key stops the tool before anything is written.

## Contents

- [What it does](#what-it-does)
- [Requirements](#requirements)
- [Install](#install)
- [Use](#use)
- [Using the tools without Claude](#using-the-tools-without-claude)
- [Limits](#limits)
- [What has been tested](#what-has-been-tested)
- [Related projects](#related-projects)
- [Better BibTeX](#better-bibtex)

## What it does

| Piece | What it does | Source |
|---|---|---|
| Zotero MCP server | Lets Claude search your library and add papers. It cannot modify a Word document. | [`zotero-mcp-server`](https://github.com/54yyyu/zotero-mcp) (third party) |
| `SKILL.md` | The rules Claude follows | this repository |
| `zotero_docx_cite.py` | Inserts in-text citations into a copy of an existing Word document | this repository |
| `zotero-word.lua` | A pandoc filter that converts a Markdown draft into a new Word document with in-text citations | this repository |
| Zotero's Word plugin | Formats the citations and builds the reference list when you click Refresh | Zotero |

The two tools read each paper's details from the running Zotero app, so there is no reference file to export and no zotero.org API key.

## Requirements

- macOS
- [Zotero](https://www.zotero.org) 10 or newer, with Settings → Advanced → "Allow other applications on this computer to communicate with Zotero" ticked
- Microsoft Word with the Zotero tab
- [Claude Code](https://claude.com/claude-code) (terminal, or the Code tab of the Claude desktop app)
- Python 3.8+, [uv](https://docs.astral.sh/uv/), and [pandoc](https://pandoc.org) 3.1.1+ (pandoc only for new text)

## Install

**Option 1, let Claude do it.** Download [`docs/zotero-claude-mcp-guide.html`](docs/zotero-claude-mcp-guide.html), open Claude in the folder where you saved it, and send the prompt from section 2.2 of the guide. The guide contains the three skill files.

**Option 2, by hand.**

```bash
git clone https://github.com/amnahsiddiqa/write-and-cite.git
cd write-and-cite
./install.sh
uv tool install zotero-mcp-server
ZOTERO_LOCAL=true zotero-mcp authorize-local --app-name "Claude (zotero-mcp)"
claude mcp add zotero --scope user -e ZOTERO_LOCAL=true -- zotero-mcp
claude mcp list
```

- `authorize-local` makes Zotero show a permission dialog; choose **Always Allow**. To take it back: Zotero → Settings → Advanced → Clear Write Authorizations.
- The last command should print `zotero: zotero-mcp - ✔ Connected`.
- Start a new Claude session afterwards.

## Use

Keep Zotero open and start Claude in any folder. Replace the parts in square brackets.

**Add a reference to Zotero**

```text
Use the zotero-cite skill. Add the paper with DOI [10.xxxx/xxxxx] to my Zotero collection "[COLLECTION NAME]" and show me the title and authors Zotero found.
```

**Insert an in-text citation into an existing Word document** (save it in Word first)

```text
Use the zotero-cite skill. In [YOUR FILE.docx], cite [PAPER: first author and year, a few title words, or a DOI] right after the words "[EXACT WORDS FROM THE SENTENCE]". Use [STYLE, e.g. Nature] style. Find the paper in my Zotero library; if it is not there, tell me instead of inventing it. Tell me which key is which paper.
```

Claude writes a copy, `[YOUR FILE].cited.docx`. The original, its formatting, comments and tracked changes stay as they are.

**Write new text with in-text citations**

```text
Use the zotero-cite skill. Write [WHAT YOU WANT], citing only papers you find in my Zotero library. If a paper I need is not there, tell me instead of inventing one. Convert it to Xmanuscript.docx in [STYLE, e.g. Nature] style and give me the list of which key is which paper.
```

In both cases, open the Word file and click **Refresh** in the Zotero tab.

## Using the tools without Claude

Citations use Zotero's 8-character item keys. To find one: `ZOTERO_LOCAL=true zotero-cli search "Querec 2006"`.

**Insert in-text citations into an existing Word document**

```bash
python3 skills/zotero-cite/zotero_docx_cite.py paper.docx \
  --after "exact words from the document" --keys S4MBRNCS \
  --after "another phrase" --keys FHV3UR4B,S6YHMYRV \
  --style nature --no-space
```

- The result is `paper.cited.docx`.
- Nothing is written if a phrase is missing, a phrase appears more than once (use more words, or `--occurrence N`), or a key is not in the library.
- Markers typed in the document, such as `[@S4MBRNCS]` or `[@S4MBRNCS; @FHV3UR4B]`, are converted too. A paragraph containing only `[@bibliography]` sets where the reference list goes; otherwise it goes at the end.
- `--style` sets the citation style for a document with no Zotero citations yet. `--no-space` suits superscript styles such as Nature.
- `--in-place` changes the document itself after making a dated backup, and refuses while the document is open in Word.
- `--help` lists all options.

**Convert a Markdown draft**

```bash
pandoc draft.md --csl ~/Zotero/styles/nature.csl \
  --lua-filter skills/zotero-cite/zotero-word.lua -o paper.docx
```

The draft cites with `[@S4MBRNCS]` and ends with a `# References` heading followed by an empty `::: {#refs}` block. Do not add `--citeproc`. A key that is not in Zotero is reported as `NOT IN ZOTERO`.

## Limits

- Personal Zotero library only, not group libraries.
- In a Word document you already have, citations can go in the main text and tables, not in footnotes, headers or text boxes.
- `zotero_docx_cite.py` reads the saved file, so save the document in Word first.
- Before Refresh, a citation inserted by `zotero_docx_cite.py` shows as "(Author, Year)".
- The Zotero MCP server can also edit, merge and delete library items. The skill tells Claude to use only search and add; that is an instruction, not a technical lock.

## What has been tested

On one Mac, with Zotero 10.0.10, pandoc 3.1.9, zotero-mcp-server 0.18.0 and Microsoft Word:

- **Tested:** searching and adding by DOI; inserting citations into Word documents that had bold, italics, a table, or earlier Zotero citations; converting new text in Nature and APA styles; Refresh in Word for all of these; connecting the server to Claude Code.
- **Not tested:** Windows and Linux, group libraries, adding by PubMed ID, footnote citation styles, very long documents, the Claude desktop app's chat.

Offline tests, which need neither Zotero nor Word:

```bash
python3 -m unittest discover tests
```

## Related projects

Zotero has no public "insert citation" function. Each project below writes the Zotero field into the document itself and relies on Refresh, as this one does. Surveyed in December 2026 from each project's own description; none was installed or run.

| Project | Approach |
|---|---|
| [AFairbairn/zotero-claude](https://github.com/AFairbairn/zotero-claude) | MCP server that inserts citations after named phrases in the document open in Word (macOS); also searches and adds by DOI |
| [Xevos117/mcp-zotero](https://glama.ai/mcp/servers/Xevos117/mcp-zotero) | MCP server that converts `[@KEY]` markers in a `.docx` or `.odt` into citations in a copy; uses a zotero.org API key |
| [Jayaram-Nambiar/zotero-mcp](https://github.com/Jayaram-Nambiar/zotero-mcp) | MCP server that converts `{{zotero:KEY}}` markers in a `.docx`; paragraphs with a marker are rebuilt from plain text |
| [rajaianm/Zotero_claude_word_connector](https://github.com/rajaianm/Zotero_claude_word_connector) | Scripts and a Claude Code agent that convert `{@P017}` placeholders in Markdown or `.docx` |
| [54yyyu/zotero-mcp](https://github.com/54yyyu/zotero-mcp) | The Zotero MCP server this skill uses; it has no Word tools |

Also relevant: a [Zotero forum request](https://forums.zotero.org/discussion/134719/feature-request-one-click-conversion-of-citation-placeholders-into-zotero-citations-in-word) (November 2026) for built-in conversion of citation placeholders in Word.

This project differs in four ways: no zotero.org API key, the Word document's formatting is kept, the original file is not changed by default, and nothing is written when a phrase or key is wrong.

## Better BibTeX

[Better BibTeX](https://retorque.re/zotero-better-bibtex/) is a Zotero plugin and the established community route for Markdown → Word with live citations. This project does not need it.

| | Better BibTeX route | This project |
|---|---|---|
| Extra install in Zotero | The plugin | None |
| Key in the draft | `[@querec2006yellow]`, readable | `[@S4MBRNCS]`, Zotero's code |
| Reference file | `refs.bib`, kept updated by Zotero | None |
| New text → Word | Its `zotero.lua` pandoc filter | `zotero-word.lua` |
| Citing in a Word document you already have | Not offered | `zotero_docx_cite.py` |
| Adding papers by DOI | Not its job | The Zotero MCP server |
| Maintained by | A long-standing, widely used project | This repository |

**When it is worth it:** you also write in LaTeX, Quarto or Markdown, or you want citation keys you can read and type. **Not needed:** your writing is mainly in Word.

**How that route goes.** This outline is from the plugin's documentation; it was not tested here, and its Zotero 10 support was not checked.

Setup, once:

1. Install the plugin: download its `.xpi` file, then in Zotero: Tools → Plugins → gear icon → Install Plugin From File, and restart Zotero. It then gives every item a citation key.
2. Set up an automatic export: right-click a collection → Export Collection → format "Better BibLaTeX" or "Better CSL JSON" → tick "Keep updated" → save as `refs.bib` in your writing folder.
3. Download its pandoc filter, `zotero.lua`, into the same folder.

Each time you write:

1. Claude reads `refs.bib` for the papers and their keys.
2. Claude writes the draft in Markdown, citing with those keys.
3. Claude converts the draft with pandoc and `zotero.lua`, with Zotero running.
4. You open the Word file and click Refresh.

Better BibTeX would replace only `zotero-word.lua`; the other pieces stay. Accepting Better BibTeX keys in this project's tools is not implemented.

## Disclaimer

An independent project, not made or endorsed by Zotero, Anthropic or Microsoft. Keep a backup of any document you run it on, and check the citations after Refresh.

## Licence

[MIT](LICENSE)
