<div align="center">

<img src="assets/logo.svg" alt="OfficeCLI Academic Word" width="720">

# OfficeCLI Academic Word

**A `wordrev` CLI and agent skill for reproducible academic DOCX revision and thesis formatting that keeps the source unchanged, preserves live citation fields, and reports exactly what was checked.**

[![Synthetic tests and packaging](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml)
[![License MIT](https://img.shields.io/badge/license-MIT-39744b)](LICENSE)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-356484)
![Native steps: macOS + Word](https://img.shields.io/badge/native_steps-macOS_%2B_Word-555)

English · [简体中文](README.zh-CN.md) · [繁體中文](README.zh-TW.md)

[Watch the demo](#demo) · [Get started](#start) · [Limits](#boundaries) · [Check it](#check)

<img src="assets/hero.svg" alt="Diagram: with Word available, wordrev runs init, audit (rendered through Word by default), layout, build and verify; without Word, make_thesis_fixture.py writes synthetic-thesis.docx and contract.json, thesis_integrity.py writes check.json, and the checker exits with code 2 on a failing fixture" width="960">

<sub>Schematic of the document workflow. It contains no real manuscript.</sub>

</div>

`officecli-word-revision` provides the `wordrev` command and an agent-readable skill. Keep the source immutable, build a separate candidate, preserve live citation fields, and report exactly what was checked. This is a **development preview**, currently `0.1.0.dev5`; it is not a universal, configuration-free DOCX comparison service.

## Demo

<a href="https://www.youtube.com/watch?v=jhrOrnbdLlM"><img src="https://i.ytimg.com/vi/jhrOrnbdLlM/maxresdefault.jpg" alt="30-second overview" width="400"></a> <a href="https://www.youtube.com/watch?v=Y5JtJIIkwZU"><img src="https://i.ytimg.com/vi/Y5JtJIIkwZU/maxresdefault.jpg" alt="DOCX integrity walkthrough" width="400"></a>
<br><sub>30-second overview (0:30) · DOCX integrity walkthrough (3:19) · English / 繁體中文 captions · synthetic DOCX</sub>

Read-only structural checks on synthetic academic DOCX files, including four negative cases and a read-only Word view. This demonstration does not run native revision, native layout or Zotero citation refresh. Both videos are silent and edited, with burned-in Traditional Chinese and English captions.

## Why use it

| Without it | With `wordrev` |
| --- | --- |
| Revising the manuscript in place leaves no separate record of what changed. | The source stays unchanged. `manuscript_revision` builds a separate candidate with native tracked revisions, accepted and rejected copies, and QA. |
| Sections, page numbers, captions and the bibliography are checked by eye. | `thesis_integrity.py` checks them read-only against a contract bound to the document and exits with code `2` when a check fails. |
| A tool says it is done, and you cannot tell what was actually checked. | Structural checks, native rendering, Zotero refresh, visual review and scholarly validity are reported as separate claims. |

## What it does

| Workflow | Supported scope | Required input |
|---|---|---|
| `manuscript_revision` | Native tracked revisions, accepted/rejected copies, layout and QA | Source as format authority, accepted content and a project adapter; private adapters are not included |
| `thesis_format` | A chapter, chapter batch or already merged thesis; styles, sections, page numbering, captions and reference layout | A versioned institution profile and explicit style/section mappings; no automatic chapter merging |
| Structural integrity | Read-only checks of bound content blocks, sections, fields, footnotes, captions and bibliography | A DOCX and its matching integrity contract |

Phase fingerprints and cached results support recovery. Frozen statistical artifacts are consumed through a manifest; this project does not run models or call NotebookLM. Structural checks, native rendering, Zotero refresh, visual review and scholarly validity are separate acceptance claims.

<a id="start"></a>

## Get started

**Ask your agent**

> Read AGENTS.md and docs/agent-quickstart.md in my officecli-word-revision checkout. Run the no-Word first check on a synthetic document, then tell me what a job for my thesis would need before any native Word step.

Start at [AGENTS.md](AGENTS.md) and [the agent quickstart](docs/agent-quickstart.md); the [skill](skills/officecli-word-revision/SKILL.md) holds the scenario rules. Treat `audit` as potentially native: it checks tools and renders through Word by default.

**Install the CLI** (Python 3.10 or newer, CI tests 3.11; POSIX shell; these commands do not start Word)

```sh
git clone https://github.com/lzhs1995/officecli-word-revision.git && cd officecli-word-revision
python3 -m venv .venv && .venv/bin/python -m pip install .
.venv/bin/wordrev --version
.venv/bin/wordrev --help
```

`wordrev --version` prints `wordrev 0.1.0.dev5`. The package declares the `wordrev` entry point in [pyproject.toml](pyproject.toml). These commands install current `main`, the source CI tests. To use the pinned development runtime instead, run `git checkout --detach 47f9d43be54f9320c14d32a39d4f0ce073bb4320` before installing; that commit does not include the native-closure changes from #11 described under [Native execution and limits](#boundaries). Pin a reviewed commit or release for a real job. Keep existing installations and in-flight jobs on their original version until an explicit handover.

For native production, install Microsoft Word, OfficeCLI and Poppler (`pdfinfo`, `pdftoppm`, `pdftotext`, `pdfimages`) separately. Citation creation or refresh also requires Zotero Desktop and its Word plugin. This package does not silently install applications, grant permissions or configure your citation library.

## First check: no Word required

From the repository root, generate a synthetic document and run its read-only structural checker. Use a new output directory:

```sh
.venv/bin/python skills/officecli-word-revision/scripts/make_thesis_fixture.py   --out-dir ./example-run
.venv/bin/python skills/officecli-word-revision/scripts/thesis_integrity.py   --docx ./example-run/synthetic-thesis.docx   --contract ./example-run/contract.json   --output ./example-run/check.json
```

The generator writes synthetic files; the checker reads the DOCX and writes a JSON report without changing the document. Its success proves only the contract's structural scope. For a real document, supply a contract bound to that document; do not reuse the synthetic contract.

Negative fixtures include `missing-reference`, `appendix-restart`, `bibliography-order` and `clipped-image`; select one with `--case`, for example `--case appendix-restart --out-dir ./bad-restart`. The generator validates the expected outcome; running the checker on a failing fixture returns exit code `2`. See [the integrity contract](skills/officecli-word-revision/references/thesis-integrity.md).

## Work on a real document

First read the [scenario instructions](skills/officecli-word-revision/SKILL.md) and inspect `wordrev init --help`. Create a job with explicit source, adapter/profile, outputs and mappings. `manuscript-revision` initialization requires an accepted content source and a project adapter; thesis initialization requires a scope. The bundled RUC profile is an example based on a supplied requirements snapshot, not a guarantee of current institutional compliance. For another institution, create an appropriate profile and verify each rule against its actual source; do not apply RUC defaults automatically.

With a reviewed job and the native prerequisites ready:

```sh
.venv/bin/wordrev audit --job /absolute/path/job.json --resume
.venv/bin/wordrev layout --job /absolute/path/job.json --resume
.venv/bin/wordrev build --job /absolute/path/job.json --resume
.venv/bin/wordrev verify --job /absolute/path/job.json   --run-dir /absolute/path/run --resume
```

**`audit` is not a purely offline command.** It checks the toolchain and, by default, renders the source through Word. `layout` also invokes the audit. Coordinate native access before either command; review the audit before continuing to writes. Keep `notebooklm` disabled and `statistics.allow_execution` false. Outputs must be separate from the source and existing final deliveries.

<a id="boundaries"></a>

## Native execution and limits

- **One native writer per Word/Zotero integration instance.** Agents sharing an instance must use the same coordination and OS lock. Separate output folders or different tool names do not authorize concurrent native writers. Independent frozen-file reading and QA can run in parallel.
- A timeout or uncertain close retains recovery evidence. Read back the original operation; do not clear pending state, kill another user's application or replay a job merely to obtain a clean status.
- Native paths have been exercised on **macOS with Microsoft Word**, with task-specific acceptance limits. The bounded Windows Word-only PDF worker has also completed one synthetic native export/close/exit lifecycle and separate PDF QA. A complete Windows production workflow, dual-worker performance and the Windows Zotero plugin route have **not been accepted**. Linux is suitable for static and synthetic checks, not native Word rendering.
- Live Zotero citation/bibliography fields require the Word plugin route. OfficeCLI, library APIs and screenshots cannot substitute for native field creation or refresh. A macro returning does not prove refresh completed, and Refresh cannot create a bibliography that does not exist yet.
- A known native AutoFit path has encountered Word error `-10006`; this documentation update does not establish that it is fixed. Check the relevant native evidence for the version and environment you use.
- CI runs synthetic tests and packaging checks on Ubuntu and macOS, plus one Windows test of prepared-export identity. It does not run licensed Word/Zotero applications or certify research conclusions. The RUC profile is not an official university endorsement.

The PDF service separates native closure from offline QA. `--native-only`
retains the frozen PDF and reports `NATIVE_CLOSED_AWAITING_QA`; it does not claim
full acceptance or external reservation release. Registered worker aliases share
the existing native lock and pending marker. Windows binds the owned document
through `Window.Hwnd`, requests normal Quit, and requires a separate read-only
exit observation after its PowerShell host ends. See [macOS native phases](skills/officecli-word-revision/references/mac-word-pdf.md)
and [Windows worker evidence](skills/officecli-word-revision/references/windows-word-pdf.md).
These additions came with [#11](https://github.com/lzhs1995/officecli-word-revision/pull/11); the pinned development runtime `47f9d43` does not include them.

## Version scope

Recorded on **2026-12-05** from the GitHub repository:

| Channel | Identity | Meaning |
|---|---|---|
| `main` | `0.1.0.dev5` / `a627a71` (2026-11-30) | The source the install commands use and CI tests; adds #10–#14 after the pinned runtime, including the native-closure changes from #11; not released |
| Pinned development runtime | `0.1.0.dev5` / `47f9d43be54f9320c14d32a39d4f0ce073bb4320` | The optional pin above; development preview, not a stable-production promise |
| Latest release | [`v0.1.0.dev5`](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev5) / `9ef3f11` (2026-10-24) | Older than both rows above, though it has the same package version |

The package version and Git commit identify different things. Do not assume an older tag with the same package version points to this commit.

## Three complementary projects

| Project | Responsibility | Boundary |
|---|---|---|
| [Multi-Agent Collaboration (MAC)](https://github.com/lzhs1995/multi-agent-collaboration) | Collaboration, handoffs, ownership and recovery protocols | Does not make an unsafe shared Word instance parallel |
| [thesis-refiner](https://github.com/lzhs1995/thesis-refiner) | Dissertation review, evidence assessment and author decisions | Scientific acceptance remains distinct from document QA |
| **OfficeCLI Academic Word** | DOCX production, fields, formatting and native Word/PDF verification | Consumes approved content/results; does not estimate models or run NotebookLM |

These are complementary responsibilities, not an automatic installation dependency or permission grant. Statistical tools remain upstream; see [RStudio integration](docs/rstudio-integration.md).

## Use with an agent

Start at [AGENTS.md](AGENTS.md) and [the agent quickstart](docs/agent-quickstart.md). Claude and Gemini entry files point to the same instructions. Clients differ in filename discovery, skill installation and import behavior: **these files do not prove automatic loading or universal client support**. If your client does not discover them, explicitly ask it to read the files before acting.

Install the CLI and skill from the same commit. Register or copy `skills/officecli-word-revision` only through your client's documented skill mechanism; inspect existing targets first. No MCP reconfiguration or active-task migration happens automatically.

## Documentation and development

- [Manuscript revision](skills/officecli-word-revision/references/manuscript-revision.md) and [thesis formatting](skills/officecli-word-revision/references/thesis-format.md)
- [Whole-thesis guide](skills/officecli-word-revision/references/full-thesis-formatting.md), [rule provenance](skills/officecli-word-revision/references/ruc-rule-sources.json) and [electronic appendices](skills/officecli-word-revision/references/electronic-appendices.md)
- [Native closeout](skills/officecli-word-revision/references/native-closeout-evidence.md) and [rendering evidence](skills/officecli-word-revision/references/rendering-and-handoff-evidence.md)
- [Archived maintenance notes](docs/MAINTENANCE-NOTES.md), [release notes](CHANGELOG.md) and [release checklist](docs/release.md); dated reports retain their historical scope. The maintenance notes keep the earlier Simplified Chinese guide in full, including its known-limitations list and RStudio section.

<a id="check"></a>

## Check it

```sh
.venv/bin/python -m unittest discover   -s skills/officecli-word-revision/scripts -p 'test_*.py' -v
.venv/bin/python -m pip wheel . --no-deps --wheel-dir dist
```

These are the last two steps of the `Synthetic tests and packaging` workflow, which runs them with Python 3.11 on Ubuntu and macOS. Before them, CI installs the package, runs `wordrev --version`, and runs the checker on the valid fixture and all four negative fixtures, expecting exit codes `0` and `2`. The unit tests end like this in the Ubuntu job of the CI run on `a627a71`:

```text
Ran 228 tests in 25.474s

OK (skipped=1)
```

Read [SECURITY.md](SECURITY.md) for safe reporting. Publish generic code, rules and synthetic fixtures only. Keep real manuscripts, datasets, private adapters, credentials and execution logs out of public changes. Code is MIT licensed; external software and fonts keep their own licenses. This is not an official product of Microsoft, OfficeCLI, Zotero or Renmin University of China.

## Related projects

- [thesis-refiner](https://github.com/lzhs1995/thesis-refiner): evidence-traced thesis refinement, with NotebookLM review of a frozen PDF and local verification.
- [clauder-rstudio-workbench](https://github.com/lzhs1995/clauder-rstudio-workbench): live R execution and compareGroups in RStudio, the source of statistical results in [RStudio integration](docs/rstudio-integration.md).
- [Yang PPT Framework](https://github.com/lzhs1995/yang-ppt-framework): an agent skill for academic framework diagrams and native PowerPoint box-and-line layouts.
- [Academic LLM Wiki](https://github.com/lzhs1995/academic-llm-wiki): an Obsidian research vault shared by several agents, with citation and link validators.
- [RUC-thesisdown](https://github.com/lzhs1995/RUC-thesisdown): a planned RUC bookdown thesis template; no template source yet.

[MIT License](LICENSE) · © 2026 lzhs1995
