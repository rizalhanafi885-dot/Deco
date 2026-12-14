# OpenCode Word Academic Assistant

Local-first OpenCode project for editing Word documents, creating editable tables and charts, and applying source-linked Indonesian academic-writing profiles.

## What's included

- `Office-Word-MCP-Server/`: file-based Word MCP server. Its upstream MIT license is retained; local changes set newly inserted headings, paragraphs, and table text to black.
- `.opencode/skills/academic-writing-indonesia/`: project-local workflow for makalah, articles, skripsi, tesis, and disertasi.
- `PEDOMAN_UIN_RIL_FEBI.md` and `profiles/uin-ril-febi.yml`: linked UIN RIL/FEBI guidance, with uncertain/outdated settings explicitly marked.
- KitchenSink4Word is an **external MCP dependency**, not bundled here. It supplies live Word editing and native editable charts (`bar`, `column`, `line`, `pie`, `scatter`) and tables.

The sample `.docx`, backups, local OpenCode config, virtual environments, caches, and generated documents are intentionally excluded.

## Requirements

- OpenCode V2
- `uv` (includes `uvx`); the file server requires Python 3.11+, while `uvx` provisions Python 3.12+ for KitchenSink4Word
- Desktop Microsoft Word for live editing and some Word-specific operations

## Setup

1. Extract or clone this folder.
2. Run:

```powershell
Set-ExecutionPolicy -Scope Process Bypass
.\setup.ps1
```

Setup uses `%USERPROFILE%\Documents` by default. To allow access to another documents folder:

```powershell
.\setup.ps1 "C:\Your\Documents\Folder"
```

Replace `C:\Your\Documents\Folder` with the folder on your own computer. The script detects the cloned project location automatically and never writes repository-specific paths into Git.

3. Open this folder in OpenCode and use it directly. The setup script writes MCP settings to the global OpenCode config, while the project skill and academic profile stay inside this folder. The file server is launched with `uv`; KitchenSink4Word is launched separately with `uvx`.

The allowed-root list is a security boundary: only add folders the user intends the tools to read or edit. Keep `.opencode/opencode.json` local; do not commit personal paths.

## Examples

- “Buatkan makalah akademik tentang dampak fintech terhadap inklusi keuangan di Indonesia, 12 halaman.”
- “Buat skripsi dari topik ini dan cari referensi ilmiah terbaru.”
- “Lanjutkan dokumen ini menjadi artikel ilmiah lengkap dengan footnote dan daftar pustaka.”
- “Revisi dokumen, cari sumber yang masih kurang, tambahkan sitasi, dan rapikan format Word.”
- “Buat tabel Word dari data yang saya berikan. Judul tabel di atas dan sumber di bawah.”
- “Buat grafik garis Word yang bisa diedit dari data terlampir; pertahankan nilai apa adanya dan beri satuan serta sumber.”
- “Format draf artikel ilmiah dengan profil UIN RIL/FEBI yang terverifikasi; seluruh teks hitam.”
- “Tinjau sitasi dan daftar pustaka, lalu tandai sumber yang DOI-nya belum terverifikasi.”

Chart and table operations use the existing KitchenSink4Word MCP; no separate chart repository is required.

## Academic integrity

Do not fabricate sources, data, quotations, or results. Cite sources actually used and verify journal DOIs. Do not optimize prose for AI detectors or promise a Turnitin score. Follow the relevant course, faculty, journal, and university disclosure rules.

## Institution-specific formatting

There is no single profile for every makalah, skripsi, tesis, and disertasi. The UIN RIL article profile is not automatically the rule for a coursework makalah or a conventional skripsi. Check the source and status in `PEDOMAN_UIN_RIL_FEBI.md` before formatting a submission.

As of 14 December 2026, the project knows that the FEBI 2025 Juknis and FEBI 2023 skripsi guide are officially linked, but automated access to the source servers was blocked. Values in the PDF files must be verified from an uploaded official copy or an accessible browser download before they replace a historical or partially verified profile.

## License

Project files are licensed under MIT; see `LICENSE`. The bundled Word server retains its upstream MIT license in its subfolder. KitchenSink4Word is an external AGPL-3.0 dependency and is not bundled; see `THIRD_PARTY_NOTICES.md`. Each component's license remains applicable to that component.
