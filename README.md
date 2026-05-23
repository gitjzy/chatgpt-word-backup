# ChatGPT Conversation Word Backup

A Tampermonkey userscript that exports ChatGPT conversations to Word-compatible backups.

It is built for the newer ChatGPT web UI, where messages may be virtualized instead of fully rendered in the DOM. The script prefers the conversation data cache/API when available, then falls back to visible DOM extraction for images and edge cases.

## Features

- Export ChatGPT conversations as DOCX or Word-compatible DOC.
- Preserve uploaded user images, assistant images, code blocks, tables, and formulas.
- Convert many LaTeX/KaTeX formulas into Word-friendly math text/OMML.
- Auto-save backups to a local folder with month and project subfolders.
- Handle ChatGPT project conversations without naming every export after the project.
- Filter page noise such as profile avatars, controls, copy/share buttons, and reasoning detail panels.
- Avoid exporting visible/expanded reasoning details or internal tool output as normal assistant messages.
- Right-click the floating export button to open a lightweight image viewer for the latest conversation image.
- In the image viewer: use arrow keys to switch images, mouse wheel to zoom, drag to pan, and right-click to exit.

## Install

1. Install Tampermonkey in Chrome or Edge.
2. Open `chatgpt-word-backup.user.js` from this repository.
3. Copy the script into a new Tampermonkey userscript and save it.
4. Open or refresh a ChatGPT conversation.
5. Click the floating `导出会话` button.

## Usage Notes

- For auto-save, choose a folder when prompted by the script.
- The DOCX button writes directly to the selected auto-save folder and also creates a debug log.
- ChatGPT changes its frontend often. If export breaks, please open an issue with:
  - the script build string shown at the bottom of the panel,
  - whether the conversation is inside a project,
  - what was missing or incorrectly included,
  - screenshots or a sanitized debug log if possible.

## Why This Exists

ChatGPT's current frontend no longer always keeps the full conversation rendered in the page. Older DOM-only exporters can miss assistant messages, images, formulas, or project titles. This script combines API-backed conversation recovery with DOM image fallback so backups are more complete.

## Privacy

The script runs in your browser. Auto-save writes to the local folder you select. Review the code before use, especially because it needs broad Tampermonkey permissions to fetch embedded images.

## License

MIT
