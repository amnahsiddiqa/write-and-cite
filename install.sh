#!/bin/sh
# Install the zotero-cite skill for the current user, so Claude Code loads it in every folder.
set -e
src="$(cd "$(dirname "$0")" && pwd)/skills/zotero-cite"
dest="$HOME/.claude/skills/zotero-cite"
mkdir -p "$dest"
cp "$src/SKILL.md" "$src/zotero_docx_cite.py" "$src/zotero-word.lua" "$dest/"
echo "Installed to $dest:"
ls -1 "$dest"
echo "Start a new Claude session to use it."
