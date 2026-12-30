<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/img/wordmark-dark-940.png">
    <img src="docs/img/wordmark-940.png" alt="PatruFoi" width="420">
  </picture>
</p>

<p align="center">
  <b>An offline office suite for students, beginners and older PCs.</b><br>
  Documents, PDFs, presentations and spreadsheets. No account, no telemetry, no AI inside, no internet.
</p>

<p align="center">
  <a href="README.ro.md">Română</a> ·
  <a href="docs/qa/README.md">How it was tested</a> ·
  <a href="CHANGELOG.md">Changelog</a> ·
  <a href="LICENSE">MIT licence</a>
</p>

<p align="center">
  <a href="https://github.com/cbchinaski/patrufoi/actions/workflows/ci.yml"><img src="https://github.com/cbchinaski/patrufoi/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
</p>

![A school project open in PatruFoi Scriitor](docs/img/screenshots/writer.png)

## How it started

PatruFoi began as two separate ideas, each from a practical need of my own:

- **A Markdown editor with two views.** I wanted to edit the same `.md` file visually, as in a word processor, or
  directly as source.
- **A PDF tool that can sign.** Adding a signature to a document should not require a subscription.

Putting both in one application was the first product decision: one place to open, edit and sign everyday documents.

The idea also developed through my involvement in Asociația VitalEdu, a Romanian association whose work includes helping
children, especially those from less advantaged backgrounds, keep up with their classmates at school. There I saw a
recurring need: a free office suite that is easy to install and quick for beginners to understand, with no telemetry and
no internet connection. It also often had to run on an older family computer.

It was a well-defined problem, and AI-assisted development made it realistic for one person to take on. I decided it was
worth the effort. Presentations and spreadsheets joined the plan, and the need became a list of concrete requirements:

- **No account, no internet:** the app blocks every external request.
- **Modest hardware:** including 32-bit Windows 10.
- **Simple installation:** no administrator rights, with a portable version available.
- **Made for beginners:** a Romanian interface and ready-made templates.
- **Standard files:** `.docx`, `.pdf`, `.pptx` and `.xlsx`, which a teacher can open in Microsoft Office.

The name means "four leaves", as in a four-leaf clover: one for each module.

I am a QA engineer, not a developer. I defined the product, made the decisions and tested it; AI models wrote the code
under my direction. [How that worked](#how-ai-was-used) is described below.

## Four modules

| | |
|---|---|
| ![Spreadsheet with a budget and a chart](docs/img/screenshots/sheets.png) | **Tabel (spreadsheets)**<br>`.xlsx` and `.csv`, formulas across sheets, charts, pivot tables, conditional formatting, filters, table styles. |
| ![Presentation with a chart](docs/img/screenshots/slides.png) | **Prezentări (presentations)**<br>`.pptx`, themes, charts, tables, shapes, transitions, speaker notes and presenter mode. |
| ![PDF with a highlighted sentence](docs/img/screenshots/pdf.png) | **PDF**<br>Read, search, highlight, draw, sign, fill in forms. Rotate, reorder, extract and merge pages. Turn photos into a PDF. |
| ![Home screen](docs/img/screenshots/home.png) | **Scriitor (documents)**, shown above<br>`.docx` with real pages, Markdown in visual or source view, and plain text (`.txt`). Tables, images, headers and footers, Romanian spell checking and a diacritics bar. |

32 templates cover school reports, letters, CVs, budgets, timetables and presentations.

## Design decisions

- **Offline by construction.** The app blocks every external request. An automated test records Chromium's own network
  log and checks that nothing left the computer.
- **Your original file is respected.** For most edits, saving a `.docx` or `.xlsx` changes only what you edited and keeps
  the rest of the file. When that is not possible, the app tells you.
- **Nothing is lost quietly.** Atomic saves, local auto-save and recovery, and warnings before content is dropped.
- **Limited file access.** The app opens only files you picked, double-clicked or used recently.

Built with Electron, React and TypeScript, with a Rust engine for PDF and `.xlsx` work.

## How it was tested

Testing is the part of this project I care about most. It combined four methods:

| Method | What it covered |
|---|---|
| **Automated** | 166 Playwright end-to-end tests on the real desktop app, 837 unit tests, 115 Rust tests |
| **Manual and exploratory** | Everyday tasks from start to finish, by hand; findings became fixes, features and tests |
| **Comparison with Microsoft Office** | Public real-world files opened, edited and saved in PatruFoi, then checked in Word, Excel and PowerPoint |
| **Real hardware** | A modest laptop at home, and a clean 32-bit Windows 10 virtual machine with 2 GB of RAM and no network |

![The same workbook in PatruFoi and in Microsoft Excel](docs/img/screenshots/compare-excel.png)

*A workbook created in PatruFoi, and the same file rendered by Excel. The default chart colours and the number separators
differ; the data, formulas and layout carry over.*

The comparison with Office changed the product. Early versions rebuilt a spreadsheet on every save and silently lost
images, tables and formatting rules. That finding led to a new save engine. In the later check on 45 real workbooks, all
88 comparisons with the same edit made in Excel matched.

**[Read the full testing story](docs/qa/README.md)**: the method, the numbers, their limits, and six bugs worth knowing about.

## One month of development

| When (2026) | Milestone | End-to-end tests |
|---|---|---:|
| 24 November | First commit; name, logo and the four modules defined | 0 |
| 25 November | 0.3.0, first pilot packages | 26 |
| 28 November | 0.6.2 validated on a clean 32-bit, 2 GB machine | 62 |
| 30 November | Measured on a modest laptop at home; hands-on use drives the next features | 75 |
| 19–20 December | Two complete usage audits; unit tests grow from 108 to 268 overnight | 104 |
| 22 December | Office comparison; `.xlsx` and `.docx` saving redesigned | 139 |
| 23 December | 1.0.0, the first public version: pivot tables, templates, PowerPoint-like slides | 165 |

285 commits, made on 11 separate days. The working history stays private; this repository starts from the first public version.

## How AI was used

Openly, and as a central part of the project.

- **My part:** the problem, requirements, priorities, product decisions, manual and exploratory testing, bug triage, and
  the decision on what was good enough to ship.
- **The models:** Claude, Gemini, and Qwen running locally on my own computer wrote code, tests and technical reviews.
- **The rule:** work was reviewed against a written brief, often by a different model from the one that wrote it.
  Plausible code was not enough; it had to pass tests and open correctly in real applications. Some work was rejected
  and redone.
- **The orchestration:** I also built a separate tool to queue tasks for the local model, hold its output in quarantine
  and accept or reject it after review. PatruFoi was one of the projects run through it.

The finished app contains no AI and needs none.

## Install

PatruFoi runs on Windows 10 and 11.

**Recommended:** [install it from the Microsoft Store](https://apps.microsoft.com/detail/9NPD4J6MMTH3). It is free, the package is
signed by Microsoft, and updates come through the Store.

**Alternative:** get the installer or the portable `.zip` from [Releases](../../releases). No administrator rights are
needed.

> [!NOTE]
> The GitHub installer is not digitally signed, so Windows SmartScreen may show "Windows protected your PC". Check that you
> downloaded it from this page, then choose **More info → Run anyway**. If Smart App Control is on in Windows 11, it can
> block unsigned apps with no such option. Please do not turn it off just for PatruFoi.

## Build from source

You need Windows, Node.js, Rust (MSVC) and the Visual C++ build tools.

```powershell
rustup target add x86_64-pc-windows-msvc i686-pc-windows-msvc
npm ci
npm run build:native
npm run build
npm start
```

Tests, after `build:native`:

```powershell
npm run typecheck
npm run test:unit
npm run test:smoke
```

`test:smoke` runs the Rust and end-to-end tests. Some of them use the system clipboard.

## Known limitations

- The interface is in Romanian only.
- Complex Office files can look different. Macros are not supported; links inside `.pptx` files are lost on save, with a warning.
- Some advanced pivot tables are saved as plain values.
- The last full check on a clean 32-bit machine was on version 0.6.2; newer versions still need it.
- A few source files are too large and need splitting, starting with the spreadsheet workspace.

## Licence

[MIT](LICENSE), by Claudiu Banu. Third-party components are listed in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md), and
dictionary licences in [resources/dictionaries/LICENSES.md](resources/dictionaries/LICENSES.md).

PatruFoi is an independent project, not affiliated with Microsoft. Microsoft, Word, Excel, PowerPoint and Windows are
trademarks of the Microsoft group of companies.
