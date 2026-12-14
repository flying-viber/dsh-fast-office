# dsh-fast-office

English | [中文](README.zh.md)

A **sub-second Office preview & on-demand OnlyOffice editing plugin** for [DeepSeek Harness (DSH)](https://github.com/deepseek-ai/dsh), deeply optimized from [dake6767/dsh-onlyoffice](https://github.com/dake6767/dsh-onlyoffice).

## Highlights

- **Sub-second Default Fast Preview**: `.docx`, `.xlsx`/`.xls`/`.csv`, and `.pptx` open immediately via lightweight pure-JS renderers (`docx-preview`, SheetJS, and a built-in OOXML slide renderer) without booting `x2t.wasm` or OnlyOffice iframes.
- **On-Demand Full OnlyOffice Editing + Idle Prewarm**: Click **Edit** in the toolbar to launch the full OnlyOffice editor. While previewing, the plugin warms only the active document type's compressed SDK assets into browser HTTP cache during idle time (`requestIdleCallback`, zero extra memory).
- **Reliable Save-Back UX**:
  - Auto-save enabled out of the box (`autoSave: true`, 1.5s idle debounce).
  - Explicit **Save** button and live status badge (`Unsaved` / `Saving…` / `Saved`) in the toolbar, plus `Ctrl/Cmd+S` and OnlyOffice's header save icon.
  - Clicking **Preview** flushes any pending edits and refreshes the preview immediately.
- **Bundled Trimmed Offline SDK & Zero-CPU Gzip Serving**:
  - Ships with a trimmed, pre-compressed OnlyOffice static SDK under `sdk/9.4.0-develop/` (zh/en locales + core Latin/CJK fonts).
  - Neuters `preload.html` so opening one document never stalls on 50 MB+ cross-editor preloads.
  - Fails fast (404) on missing optional assets in offline mode; set `allowUpstreamFallback: true` to re-enable upstream mirrors.
- **Isolated Plugin ID & Route**: Uses `fast-office` and `/dsh-fast-office`, coexisting cleanly with `@dake6767/dsh-onlyoffice`.

## Installation

```sh
dsh plugin --profile web add dsh-fast-office
```

Or install directly from `dsh-market`.

## Development

```sh
npm install
npm run pack:sdk
npm run build
npm test
```

## Credits & License

- Forked and optimized from [dake6767/dsh-onlyoffice](https://github.com/dake6767/dsh-onlyoffice), using vendored [onlyoffice-web-comp](https://github.com/electroluxcode/onlyoffice-web-comp).
- Licensed under **AGPL-3.0-only**. See [LICENSE](LICENSE) and [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
