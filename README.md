# zotero-cite

A Claude Code skill that puts **live, editable Zotero citations into Word documents**.

Claude finds papers in your Zotero library (or adds them by DOI), and the citations it places in your `.docx` are the same fields Zotero's own Word plugin writes. After one click on **Refresh** in Word's Zotero tab, they behave as if you had inserted them by hand: you can restyle them, edit them, and co-authors can keep working with them.

Claude never types a reference from memory. It can only cite a paper by the key of an item that exists in your Zotero library, and a wrong key stops the tool before anything is written.

## What it does

| You ask Claude to… | What happens |
|---|---|
| Add a paper to Zotero | Claude passes the DOI or PubMed ID to Zotero, and Zotero looks up the metadata itself. |
| Cite a paper in a manuscript you already have | Claude inserts the citation after the words you name, into a copy of your `.docx`. Formatting, comments and tracked changes are kept. |
| Write new text with citations | Claude writes a Markdown draft that cites by Zotero item key and converts it to a new `.docx`. |

In all cases you finish by opening the Word file and clicking Refresh in the Zotero tab.

## How it works

The Zotero MCP server only connects Claude to Zotero; it cannot put anything into a Word document. The citations in Word are made by two small tools in this repository.

| Piece | What it does | Where it comes from |
|---|---|---|
| Zotero MCP server | Lets Claude search your library and add papers | [`zotero-mcp-server`](https://github.com/54yyyu/zotero-mcp) (third party) |
| `SKILL.md` | The rules and steps Claude follows | this repository |
| `zotero_docx_cite.py` | Inserts Zotero citation fields into an existing `.docx` | this repository |
| `zotero-word.lua` | A pandoc filter that turns a Markdown draft into a `.docx` with Zotero citation fields | this repository |
| Zotero's Word plugin | Takes over the citations when you click Refresh | Zotero |

Both tools ask the running Zotero app for each paper's details through its local API, so no reference file, export step or zotero.org API key is needed.

## Requirements

- macOS (the only platform this has been tested on)
- [Zotero](https://www.zotero.org) 10 or newer, with **Settings → Advanced → "Allow other applications on this computer to communicate with Zotero"** ticked
- Microsoft Word with the Zotero tab (Zotero → Settings → Cite → Word Processors)
- [Claude Code](https://claude.com/claude-code) (terminal, or the Code tab of the Claude desktop app)
- Python 3.8+, [uv](https://docs.astral.sh/uv/), and [pandoc](https://pandoc.org) 3.1.1+ (pandoc is only needed for writing new text)

## Install

### Option 1: let Claude do it

Download [`docs/zotero-claude-mcp-guide.html`](docs/zotero-claude-mcp-guide.html), open Claude in the folder where you saved it, and send the setup prompt from section 2.1 of the guide. Claude installs everything and tells you when to click "Always Allow" in Zotero. The guide is self-contained: it embeds the three skill files.

### Option 2: by hand

```bash
git clone https://github.com/amnahsiddiqa/zotero-cite-skill.git
cd zotero-cite-skill
./install.sh
```

Then install and connect the Zotero MCP server:

```bash
uv tool install zotero-mcp-server
ZOTERO_LOCAL=true zotero-mcp authorize-local --app-name "Claude (zotero-mcp)"
claude mcp add zotero --scope user -e ZOTERO_LOCAL=true -- zotero-mcp
claude mcp list
```

The second command makes Zotero show a permission dialog; choose **Always Allow**. The last command should print `zotero: zotero-mcp - ✔ Connected`. Start a new Claude session afterwards: the connector and the skill are only loaded in sessions started after they were installed.

To take the permission back later: Zotero → Settings → Advanced → Clear Write Authorizations.

## Use

Keep Zotero open, start Claude in any folder, and ask in plain words. Replace the parts in square brackets.

**Add a paper to Zotero**

```text
Use the zotero-cite skill. Add the paper with DOI [10.xxxx/xxxxx] to my Zotero collection "[COLLECTION NAME]" and show me the title and authors Zotero found.
```

**Add an inline citation to a Word manuscript** (save the manuscript in Word first)

```text
Use the zotero-cite skill. In [MANUSCRIPT.docx], cite [PAPER: first author and year, a few title words, or a DOI] right after the words "[EXACT WORDS FROM THE SENTENCE]". Find the paper in my Zotero library; if it is not there, tell me instead of inventing it. Tell me which key is which paper.
```

Claude writes `[MANUSCRIPT].cited.docx` next to your file. Open it in Word and click Refresh in the Zotero tab.

**Write new text with citations**

```text
Use the zotero-cite skill. Write [WHAT YOU WANT], citing only papers you find in my Zotero library. If a paper I need is not there, tell me instead of inventing one. Convert it to Xmanuscript.docx in [STYLE, e.g. Nature] style and give me the list of which key is which paper.
```

## Using the tools without Claude

Both tools work on their own from a terminal. Citations are written with Zotero's 8-character item keys. To look one up from a terminal: `ZOTERO_LOCAL=true zotero-cli search "Querec 2006"` prints each match with its item key.

### Cite in an existing document

```bash
python3 skills/zotero-cite/zotero_docx_cite.py manuscript.docx \
  --after "exact words from the document" --keys S4MBRNCS \
  --after "another phrase" --keys FHV3UR4B,S6YHMYRV \
  --style nature --no-space
```

- The result is `manuscript.cited.docx`; the original is not changed.
- Nothing is written if a phrase is missing, a phrase appears more than once (use more words, or `--occurrence N`), or a key is not in the library.
- You can also type markers in the document yourself, such as `[@S4MBRNCS]` or `[@S4MBRNCS; @FHV3UR4B]`, and a paragraph containing only `[@bibliography]` where the reference list should go. The tool converts every marker it finds.
- A reference list is added at the end if the document has none.
- `--style` sets the citation style for a document that has no Zotero citations yet. `--no-space` suits superscript styles such as Nature.
- `--in-place` changes the document itself after making a dated backup, and refuses while the document is open in Word.

Run it with `--help` for all options.

### Convert a Markdown draft

```bash
pandoc draft.md --csl ~/Zotero/styles/nature.csl \
  --lua-filter skills/zotero-cite/zotero-word.lua -o manuscript.docx
```

The draft cites with `[@S4MBRNCS]` and ends with a `# References` heading followed by an empty `::: {#refs}` block. Do not add `--citeproc`; the filter formats the citations itself. A key that is not in Zotero is reported as `NOT IN ZOTERO` and left as plain text.

## What has been tested

On one Mac, with Zotero 10.0.10, pandoc 3.1.9, zotero-mcp-server 0.18.0 and Microsoft Word with the Zotero plugin:

- searching the library and adding a paper by DOI through the MCP server
- inserting citations into an existing document with bold, italics and a table, and into one that already had Zotero citations
- converting new text from Markdown, in Nature and APA styles
- Zotero's Refresh taking over the citations and building the reference list, for all of the above
- connecting the server to Claude Code

Not tested: Windows and Linux, group libraries, adding by PubMed ID, footnote citation styles, very long manuscripts, and the Claude desktop app's chat (as opposed to its Code tab).

The repository has offline tests for the existing-document tool that need neither Zotero nor Word:

```bash
python3 -m unittest discover tests
```

## Limits

- Personal Zotero library only, not group libraries.
- In an existing manuscript, citations can go in the main text and in tables, but not in footnotes, headers or text boxes.
- The existing-document tool reads the file on disk, so it cannot see changes you have not saved in Word, and it does not edit a document that is open in Word (it writes a copy instead).
- Until you click Refresh, a citation inserted into an existing document shows as a rough "(Author, Year)" placeholder.
- A citation's key (`S4MBRNCS`) is not readable on its own; Claude is told to hand over a "key = author, year, title" list.
- The Zotero MCP server can also edit, merge and delete library items. The skill tells Claude to use only search and add unless you ask for something else, but that is an instruction, not a technical lock.

## Related projects

There is no official way to do this: Zotero has no public "insert citation" function. Every project below, like this one, writes the Zotero field into the document itself and relies on the Word plugin's Refresh. This survey is from December 2026 and is based on each project's own description; none of them was installed or run for it.

| Project | Approach |
|---|---|
| [AFairbairn/zotero-claude](https://github.com/AFairbairn/zotero-claude) | MCP server that inserts citations after named phrases in the document that is open in Word (macOS), and also searches and adds by DOI |
| [Xevos117/mcp-zotero](https://glama.ai/mcp/servers/Xevos117/mcp-zotero) | MCP server that converts `[@KEY]` markers in a `.docx` or `.odt` into citations in a copy of the file; uses a zotero.org API key |
| [Jayaram-Nambiar/zotero-mcp](https://github.com/Jayaram-Nambiar/zotero-mcp) | MCP server that converts `{{zotero:KEY}}` markers in a `.docx`; paragraphs with a marker are rebuilt from plain text |
| [rajaianm/Zotero_claude_word_connector](https://github.com/rajaianm/Zotero_claude_word_connector) | Scripts and a Claude Code agent that convert `{@P017}` placeholders in Markdown or `.docx` |
| [54yyyu/zotero-mcp](https://github.com/54yyyu/zotero-mcp) | The general Zotero MCP server this skill uses for searching and adding; it has no Word tools |
| [Better BibTeX](https://retorque.re/zotero-better-bibtex/) | Zotero plugin with its own pandoc filter for Markdown → Word with live citations (see below) |

Related discussion: a [Zotero forum request](https://forums.zotero.org/discussion/134719/feature-request-one-click-conversion-of-citation-placeholders-into-zotero-citations-in-word) (November 2026) for built-in conversion of citation placeholders in Word. Zotero's older RTF Scan formats citations but does not create live ones.

Where this project differs: it needs no zotero.org API key, keeps the formatting of an existing manuscript, never changes the original file by default, and refuses to write anything when a phrase or key is wrong.

## What about Better BibTeX?

[Better BibTeX](https://retorque.re/zotero-better-bibtex/) is the established community route, and it works. It gives every Zotero item a stable, readable citation key such as `querec2006yellow`, keeps a `.bib` file up to date automatically, and ships a pandoc filter that turns a Markdown draft into a Word file with live Zotero citations.

This project does not need it. The pandoc filter here does the same conversion using Zotero's local API directly, so there is nothing extra to install in Zotero. The trade-off is readability: without Better BibTeX the draft cites with Zotero's own item keys (`[@S4MBRNCS]`) rather than readable ones.

### The Better BibTeX route, step by step

This outline is from the plugin's documentation, not from testing: Better BibTeX was not installed on the Mac this project was tested on, and its support for Zotero 10 was not checked. Follow the plugin's own instructions for the details.

Setup, once:

1. **Install the plugin in Zotero.** Download the `.xpi` file from the Better BibTeX website, then in Zotero: Tools → Plugins → gear icon → Install Plugin From File, and restart Zotero.
2. **Let it create citation keys.** It does this automatically for every item. The key appears in the item's details, and you can add a "Citation Key" column to the item list.
3. **Set up an automatic export.** Right-click a collection → Export Collection → format "Better BibLaTeX" or "Better CSL JSON" → tick "Keep updated" → save it as, say, `refs.bib` in your writing folder. Zotero rewrites that file whenever the collection changes.
4. **Download its pandoc filter,** `zotero.lua`, from the Better BibTeX website into the writing folder.

Each time you write:

1. Claude reads `refs.bib` to see which papers exist and what their keys are.
2. Claude writes the draft in Markdown, citing with readable keys such as `[@querec2006yellow]`.
3. Claude converts the draft with pandoc and `zotero.lua`. A few settings at the top of the draft tell the filter which citation style to use. Zotero must be running, because the filter asks Better BibTeX for each paper.
4. You open the Word file and click Refresh in the Zotero tab.

### How the two routes compare

| | Better BibTeX route | This project |
|---|---|---|
| Extra installs in Zotero | The plugin | None |
| Key in the draft | `[@querec2006yellow]`, readable | `[@S4MBRNCS]`, Zotero's code |
| Reference file | `refs.bib`, kept updated by Zotero | None; Zotero is asked directly |
| New text → Word | Its `zotero.lua` filter | `zotero-word.lua` |
| Citing in an existing Word manuscript | Not offered | `zotero_docx_cite.py` |
| Adding papers by DOI | Not its job; still needs a Zotero connector | The Zotero MCP server |
| Maintained by | A long-standing, widely used project | This repository |

Better BibTeX would replace only one piece here, the converter for new text. The Zotero connector, the skill's rules and the existing-manuscript tool would stay, and the two can be used side by side.

### When it is worth it

- **Worth it** if you also write in LaTeX, Quarto or Markdown, or want citation keys you can read and type yourself.
- **Not needed** if your work is mainly in Word manuscripts, which is what the existing-document tool is for.

Accepting Better BibTeX citation keys in this project's tools is a possible later addition; it is not implemented.

## Disclaimer

This is an independent project. It is not made or endorsed by Zotero, Anthropic or Microsoft. Keep a backup of any manuscript you run it on, and check the citations after Refresh.

## Licence

[MIT](LICENSE)
