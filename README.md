# Office Preview for Orca

Read-only offline preview for Microsoft Office Open XML files inside Orca editor tabs, running in an isolated `sandboxed-ui` frame with zero host-process privileges and zero network requests.

## Supported Formats

- **Word**: `.docx`, `.docm`
- **Excel**: `.xlsx`, `.xlsm` (multi-sheet tables, UTF-8/CJK shared strings, date/percentage formatting, merged cells)
- **PowerPoint**: `.pptx`, `.pptm` (slide deck rendering with resilient content-type cleanup for generator-produced decks)

## Security & Privacy

- Runs with `execution: "sandboxed-ui"` and `frame: "isolated"` (no Node worker, no shell access, no network access).
- Sanitizes rendered HTML trees (strips `<script>`, `<iframe>`, `<object>`, `<embed>`, `<form>`, `on*` event handlers, and `javascript:` URLs) before mounting into a Shadow DOM root.
- Automatically follows Orca's UI locale (`en` / `zh-CN` / `ko`) for toolbar and status copy.

## Installation

Install directly from Orca Settings → Plugins or via the Orca CLI:

```bash
orca plugin install apple-ouyang/orca-office-preview
```

## Development & Tests

```bash
node --test index.test.mjs
orca plugin validate .
```

## License

MIT
