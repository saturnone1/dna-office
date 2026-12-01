<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset=".github/assets/logo-dark-512.png">
    <img src=".github/assets/logo-512.png" alt="Agent Office logo" width="180" />
  </picture>
</p>

# DnA Office

Personal UI fork of [Agent Office](https://github.com/blazzbyte/agent-office).
Current personal build: **1.1.20 — COM / VSTO only**. Korean UI and response-language
support, persistent approval preferences, and LIG branding are included. Office.js
has been removed. Settings saves handle shared-reader file replacement conflicts.

For the 1.1.10 transition, see [patch notes](docs/DNA-OFFICE-1.1.10.txt) and
[the verification report](docs/COM-ONLY-REVIEW-1.1.10.md). Company Office 2024/Fasoo
compatibility and the reported company-PC save failure remain unverified in that environment.
Build with `scripts/Build-Local.ps1`; local installers are generated under
`installer/out/` and are intentionally excluded from Git. Keep API keys, settings,
certificates, and runtime data local. The upstream AGPLv3 license is retained.

An open-source, agentic AI add-in for **Microsoft Excel, Word and PowerPoint**.
Agent Office doesn't just answer questions — it executes actions on your
**live document** in a closed loop: it reads, writes, formats, charts,
**looks at the results**, and iterates until the job is done.

The add-in is **fully native and self-contained**: a single VSTO add-in embeds
the chat UI (WebView2) and executes every action through the host Office
application's COM object model — no manifests, no sideloading, no Office.js,
no local servers. You point it at any **OpenAI-compatible** LLM endpoint
(API key + model) and everything else stays on your machine.
**One MSI installs everything.**

<p align="center">
  <img src=".github/assets/demo.gif" alt="Agent Office in action" width="100%" />
</p>

## Capabilities

The agent exposes actions tailored to the active Office app:

- **Excel** — read/write ranges, tables, charts, formatting, pivot tables,
  Power Query, goal seek, sheet protection, PDF export, native equation
  insertion, range capture (vision), cell merging, row/column edits,
  range sort/filter/clear, sheet copy/move/hide, visual conditional formatting,
  data validation inspection, pivot and Power Query editing, text splitting,
  autofill, outlines, table columns, cell hyperlinks, and Ribbon commands.
- **Word** — read/write paragraphs, format text and shading, work with
  table structure and cells, lists, headers/footers, page numbers, comments,
  tracked changes, custom styles, picture formatting, document comparison,
  tables of contents and figures, citations, footnotes, find & replace, and PDF export.
- **PowerPoint** — read and capture slides, add/duplicate/move/delete slides,
  edit text and shapes, set slide backgrounds, insert tables, apply themes,
  edit speaker notes, arrange and group shapes, crop and replace pictures,
  edit embedded chart data, set animations and transitions, edit master
  styles and layouts, manage sections, find/replace slide text, edit chart labels
  and gridlines, open the native caption dialog, and export PDF.
- **All three apps** — generate pictures with a configured image provider
  and embed them in the document. Users can also insert existing image files.

Everything runs **locally and in-process**: no open ports, no proxy — the only
traffic that leaves your machine is the LLM API you configured yourself.

> **Platform:** Windows desktop Office (Excel/Word/PowerPoint 2016+ / Microsoft 365).

---

## Quick start (users)

Everything installs per-user — **no admin rights needed**.

### 0. Prerequisites

- Windows 10/11 with Office 2016+ or Microsoft 365 **desktop**.
- [.NET Framework 4.8](https://dotnet.microsoft.com/download/dotnet-framework/net48) (inbox on Windows 10/11).
- [VSTO Runtime](https://www.microsoft.com/en-us/download/details.aspx?id=105522) and the
  [WebView2 Runtime](https://go.microsoft.com/fwlink/p/?LinkId=2124703) — both are
  present on most Windows 11 machines; the MSI checks for them and tells you if
  either is missing.
- An **OpenAI-compatible LLM endpoint** (API key + model id). OpenRouter, Gemini
  and local providers are also supported.

### 1. Install the add-in

For this DnA Office fork, close all Office apps and run the locally built
`DnAOffice-1.1.20.msi`. Build it with `scripts/Build-Local.ps1`; the output is
`installer/out/DnAOffice-1.1.20.msi`. Installers are not tracked in Git.
See [the 1.1.10 verification report](docs/COM-ONLY-REVIEW-1.1.10.md)
for what has been checked and which company-PC checks remain pending.
The upstream [Agent Office releases](https://github.com/blazzbyte/agent-office/releases)
provide the original application and do not include this fork’s changes.
On the **first Office start** afterwards you'll see *"Microsoft Office Customization Installer —
Publisher cannot be verified"* → click **Install**. This prompt is expected for
unsigned builds (see [Roadmap](#roadmap)); it appears only once.

### 2. Open Excel, Word or PowerPoint

The **DnA Office** taskpane opens on the right.

### 3. Configure the model

From the Windows Start menu, open **DnA Office Settings** to save the model ID,
API endpoint, and API key under the current Windows account. Office can be closed.
The standalone app also lets you recover an unreadable settings file after
confirming that the original should be backed up.

From an Office taskpane:

1. Click the **settings icon** in the taskpane header.
2. Select your provider preset (or enter a custom base URL).
3. Enter your **API key** and **model**, then save.

The API key is stored encrypted with Windows DPAPI, bound to your Windows user.

**Custom instructions (optional):** add `customInstructions` to
`%LOCALAPPDATA%\AgentOffice\settings.json` (a string or a list of strings)
and the agent follows them on every request:

```json
"customInstructions": [
  "Always answer in German.",
  "Preserve the existing document formatting whenever possible."
]
```

**Language:** this fork includes Korean UI and a separate AI response-language
preference, in addition to the upstream languages (Settings → Language).
Any UI text can be overridden in `settings.json` with a
`"translations"` map of key → text.

### 4. Try it out

- Excel: *"read A1:B5"*, *"create a sales table with a column chart"*.
- Word: *"read the first paragraph"*, *"make the title bold"*.
- PowerPoint: *"add a summary slide with three key takeaways"*.

## Troubleshooting

- **Taskpane doesn't load / shows an error label:** check
  `%LOCALAPPDATA%\AgentOffice\host.log` — the add-in logs every failure there.
- **Add-in not listed in Office:** check **File → Options → Add-ins → Disabled
  Items** and re-enable *Agent Office* if it was moved there after a crash.

## Roadmap

- **Code signing** (removes the VSTO trust prompt + SmartScreen).
- **Auto-update** for the MSI.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) — dev setup, architecture notes and house
rules. Release history lives in [CHANGELOG.md](CHANGELOG.md); to report a
vulnerability use the private flow in [SECURITY.md](SECURITY.md) (never a public
issue).

## License

[AGPL-3.0](LICENSE) — free for the community; any derivative work (even offered as
a network service) must stay open under the same terms.
