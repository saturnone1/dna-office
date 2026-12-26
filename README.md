<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset=".github/assets/logo-dark-512.png">
    <img src=".github/assets/logo-512.png" alt="Agent Office logo" width="180" />
  </picture>
</p>

# DnA Office

[한국어](README.ko.md) · **English**

> An agentic AI add-in for **Microsoft Excel, Word and PowerPoint**: it reads, edits, formats and charts your live document through the Office COM object model, checks the result and iterates. Personal UI fork of [Agent Office](https://github.com/blazzbyte/agent-office).

![Version](https://img.shields.io/badge/build-1.1.20%20(COM%20%2F%20VSTO)-blue)
![License](https://img.shields.io/badge/license-AGPL--3.0-blue)
![Platform](https://img.shields.io/badge/platform-Windows%20Office%202016%2B%20%2F%20M365-0078D4)
![.NET Framework](https://img.shields.io/badge/.NET%20Framework-4.8-512BD4)

Current personal build: **1.1.20 — COM / VSTO only** (Office.js removed). Fork changes: Korean UI and a separate AI response-language setting, persistent approval preferences, LIG branding, and settings saves that tolerate shared-reader file-replacement conflicts. Company Office 2024 / Fasoo compatibility and a reported company-PC save failure remain unverified in that environment ([verification report](docs/COM-ONLY-REVIEW-1.1.10.md), [patch notes](docs/DNA-OFFICE-1.1.10.txt)).

<p align="center">
  <img src=".github/assets/demo.gif" alt="Upstream Agent Office demo" width="100%" />
  <br /><sub>Demo of the upstream Agent Office.</sub>
</p>

## Features

- **Excel** — ranges, tables, charts, formatting, pivot tables, Power Query, goal seek, sheet protection, sort/filter, conditional formatting, data validation, hyperlinks, PDF export, range capture for vision.
- **Word** — paragraphs, styles, tables, lists, headers/footers, comments, tracked changes, comparison, tables of contents, citations, footnotes, find & replace, PDF export.
- **PowerPoint** — slides, shapes, text, themes, speaker notes, picture crop/replace, chart data, animations and transitions, masters/layouts, sections, PDF export.
- **All three** — image generation with a configured provider, inserting existing image files.
- **Local and in-process** — no open ports, no proxy; the only outbound traffic is the OpenAI-compatible LLM endpoint you configure. The API key is stored encrypted with Windows DPAPI.

## Architecture

```mermaid
flowchart LR
  office[Excel / Word / PowerPoint] --- vsto[VSTO add-in<br/>src/ C# .NET Framework 4.8]
  vsto --> wv[WebView2 taskpane<br/>ui/ React + TS, embedded]
  wv -- "virtual origin requests" --> agent[In-proc agent]
  agent --> com[COM action executor]
  com --> office
  agent -- "API key + model" --> llm[(OpenAI-compatible LLM endpoint)]
```

More detail: [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md).

## Quick start

Per-user install, no admin rights. Prerequisites: Windows 10/11 with desktop Office 2016+ or Microsoft 365, [.NET Framework 4.8](https://dotnet.microsoft.com/download/dotnet-framework/net48), the VSTO Runtime and the WebView2 Runtime (the MSI checks for them), and an OpenAI-compatible endpoint (API key + model id; OpenRouter, Gemini and local providers also work).

1. Close all Office apps, build the installer with `scripts/Build-Local.ps1` and run `installer/out/DnAOffice-1.1.20.msi` (installers are not tracked in Git; see [`docs/LOCAL-BUILD.txt`](docs/LOCAL-BUILD.txt)).
2. On first Office start, accept the *"Publisher cannot be verified"* Office Customization Installer prompt (unsigned build).
3. Open **DnA Office Settings** from the Start menu to save model, endpoint and API key, then open Excel, Word or PowerPoint and use the taskpane.

Try: *"read A1:B5"*, *"make the title bold"*, *"add a summary slide with three key takeaways"*. Logs: `%LOCALAPPDATA%\AgentOffice\host.log`. Optional `customInstructions` and `translations` go in `%LOCALAPPDATA%\AgentOffice\settings.json`.

## Requirements

Windows desktop Office (Excel/Word/PowerPoint 2016+ / Microsoft 365). To build: MSBuild, WiX v3 for the MSI, and pnpm for the UI (`pnpm --dir ui build`); see [`CONTRIBUTING.md`](CONTRIBUTING.md).

## License and provenance

[AGPL-3.0](LICENSE). This is a personal fork of Agent Office by blazzbyte (upstream license retained); it is not an official upstream release. Keep API keys, settings, certificates and runtime data local. Security reports: [`SECURITY.md`](SECURITY.md); history: [`CHANGELOG.md`](CHANGELOG.md).
