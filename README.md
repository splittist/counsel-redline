# Counsel Redline

Browser-local comparison desk for modern Word contracts. Uploaded `.docx` files stay in the browser. The app parses OOXML, accepts or rejects existing tracked changes, diffs documents with [docxodus](https://www.npmjs.com/package/docxodus) 17.3.0, preserves modern comment threads, and exports native Word redlines plus comment diff reports.

## What it does

- Drag and drop `.docx` files or folders
- Auto-match versions, then edit a multi-pair comparison matrix
- Pre-clean each side with `none`, `accept`, or `reject`
- Produce Word redlines with `w:ins`, `w:del`, and move markup
- Preserve `comments.xml`, `commentsExtended.xml`, `commentsIds.xml`, and `commentsExtensible.xml`
- Show a comment diff report and export a ZIP
- Build a sanitized set manifest for copy-paste or optional in-browser LLM recipe generation

## Privacy

Document bytes are never uploaded. Optional LLM calls send only the sanitized manifest: file IDs, filenames, paths, sizes, timestamps, and optional title/author/heading metadata.

## Scripts

```bash
npm install
npm test
npm run dev
npm run build
```

## Engine

Comparison runs in a Web Worker with docxodus DocxDiff. WASM assets are copied from the installed package into `public/wasm` and served locally.
