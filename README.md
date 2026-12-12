<div align="center">

<img src="assets/logo.svg" alt="OfficeCLI Academic Word" width="720">

# OfficeCLI Academic Word

**A `wordrev` CLI and agent skill for reproducible academic DOCX revision and thesis formatting that keeps the source unchanged, preserves live citation fields, and reports exactly what was checked.**

[![Synthetic tests and packaging](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml)
[![License MIT](https://img.shields.io/badge/license-MIT-39744b)](LICENSE)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-356484)
![Native steps: macOS + Word](https://img.shields.io/badge/native_steps-macOS_%2B_Word-555)

English · [简体中文](README.zh-CN.md) · [繁體中文](README.zh-TW.md)

[Watch the demo](#demo) · [Get started](#start) · [Limits](#boundaries) · [Changelog](#changelog) · [Citation](#citation) · [Star History](#star-history) · [Check it](#check)

<img src="assets/hero.svg" alt="Diagram: with Word available, wordrev runs init, audit (rendered through Word by default), layout, build and verify; without Word, make_thesis_fixture.py writes synthetic-thesis.docx and contract.json, thesis_integrity.py writes check.json, and the checker exits with code 2 on a failing fixture" width="960">

<sub>Schematic of the document workflow. It contains no real manuscript.</sub>

</div>

`officecli-word-revision` provides the `wordrev` command and an agent-readable skill. Keep the source immutable, build a separate candidate, preserve live citation fields, and report exactly what was checked. This is a **development preview**, currently `0.1.0.dev5`; it is not a universal, configuration-free DOCX comparison service.

## Demo

<a href="https://www.youtube.com/watch?v=jhrOrnbdLlM"><img src="https://i.ytimg.com/vi/jhrOrnbdLlM/maxresdefault.jpg" alt="30-second overview" width="400"></a> <a href="https://www.youtube.com/watch?v=Y5JtJIIkwZU"><img src="https://i.ytimg.com/vi/Y5JtJIIkwZU/maxresdefault.jpg" alt="DOCX integrity walkthrough" width="400"></a>
<br><sub>30-second overview (0:30) · DOCX integrity walkthrough (3:19) · English / 繁體中文 captions · synthetic DOCX</sub>

Read-only structural checks on synthetic academic DOCX files, including four negative cases and a read-only Word view. This demonstration does not run native revision, native layout or Zotero citation refresh. Both videos are silent and edited, with burned-in Traditional Chinese and English captions.

## Features

![Panoramic macOS overview of offline thesis_integrity.py five-case checks in Terminal, multi-section layout and live OOXML field codes in Microsoft Word, and native PDF page QA in Preview](assets/features.png)

*Figure 1. Panoramic overview on macOS Retina (`@2x`, synthetic DOCX fixtures only): offline `thesis_integrity.py` checks across five cases in Terminal, multi-section thesis layout and live OOXML field codes in Microsoft Word, and native PDF page QA in Preview.*

### 1. Check a valid fixture

Run `thesis_integrity.py` on a generated DOCX and its matching contract without opening Word. The valid fixture reports `status=PASS` (`rc=0`), zero errors, and observed field counts across `TOC`, `REF`, `SEQ`, `PAGE`, `ZOTERO_ITEM`, and `ZOTERO_BIBL`.

### 2. Catch broken references and clipped figures

Negative fixtures fail deterministically with exit code `2` so automation halts before delivery: `missing-reference` reports `REFERENCE_TARGET_MISSING_OR_EMPTY` plus unreferenced caption `figure11`, and `clipped-image` flags `IMAGE_EXACT_LINE_HEIGHT` when exact line spacing clips an inline figure.

### 3. Audit multi-section layout and page numbering

Inspect Roman `I–V` front matter (`中文摘要`, `Abstract`, main/figure/table TOCs), heading navigation, and continuous Arabic body-to-appendix numbering. When an appendix accidentally restarts at page `1`, the [first check](#first-check-no-word-required) catches `PAGE_NUMBER_RESTART` (`rc=2`).

### 4. Preserve live Word and Zotero field codes

Keep dynamic `TOC`, bound `REF` cross-references, `ADDIN ZOTERO_ITEM CSL_CITATION` payloads, chapter-scoped `SEQ` figure/table captions, and structured three-line tables intact instead of flattening fields into static text.

### 5. Verify native Word PDF export and per-page footnotes

Export through Microsoft Word for rendered page QA, verifying page-thumbnail flow and per-page footnote restarts (`w:numRestart="eachPage"` restarting at `1` on pages `1` and `2`).

### 6. Validate `ADDIN ZOTERO_BIBL` bibliography ordering

Verify live bibliography field boundaries, entry paragraph counts, and language-grouped ordering (such as English entries before Chinese entries), catching `BIBLIOGRAPHY_VISIBLE_ORDER_OR_CONTENT` and `BIBLIOGRAPHY_ENTRY_PARAGRAPHS` with exit code `2`.

## Architecture

![Offline DOCX checks, the job pipeline, external Word and Zotero operations, PDF page rendering and saved field snapshots](assets/architecture.png)

*Figure 2. Solid arrows trace calls. Dashed arrows trace file reads or returned results.*

- **Check a synthetic document.** `make_thesis_fixture.py` creates a DOCX and its contract. `thesis_integrity.py` reads them and writes the structural findings to `check.json`. This route runs without Word.
- **Prepare and run a native job.** `wordrev init` writes a job file for review. Running the reviewed job calls its adapter and invokes OfficeCLI for document operations. By default, `audit` renders the source through Word. Jobs that require live citation refresh use the Word plug-in and Zotero; verification continues against the saved document.
- **Inspect the output.** Word exports the PDF. The pipeline calls Poppler’s `pdftoppm` to create page images for visual review. Separately, `word_field_snapshot.py` compares field snapshots from saved copies and supplied page counts. [Native execution and limits](#boundaries)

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

## Changelog

| Version | Changes | Release Date |
| --- | --- | --- |
| [0.1.0.dev5](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev5) | Source-bound manuscript roles compare complete run properties and qualified attributes, with conservative bibliography and formatting checks. | 2026-10-24 |
| [0.1.0.dev4](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev4) (pre-release) | Adds source-bound abstract, keyword and bibliography formatting with role-sidecar validation. | 2026-10-24 |
| [0.1.0.dev3](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev3) (pre-release) | Preserves the RUC profile and native Word formatting while adding Word verification and bounded cross-tool guidance. | 2026-09-27 |
| [0.1.0-dev.1](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0-dev.1) (pre-release) | First public OfficeCLI Academic Word development preview with synthetic tests and packaging. | 2026-09-10 |

Full history: [CHANGELOG.md](CHANGELOG.md) and [Releases](https://github.com/lzhs1995/officecli-word-revision/releases).

## Related projects

![Figure 3. The revision pipeline calls OfficeCLI for document operations. The other repositories support separate research tasks.](assets/related-projects.png)

GitHub metadata checked on 2026-12-08 at 21:34 Taipei time. All listed repositories use `main`. GitHub identifies this project and the listed repositories as non-forks.

### External dependency

| Repository | Role and source | Stars | SPDX | Latest commit (UTC) |
| --- | --- | ---: | --- | --- |
| [iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) | Document operations. The external Word handler adds elements to a DOCX. The local pipeline calls the executable and verifies the resulting file. [Source](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Handlers/Word/WordHandler.Add.cs#L18-L21) | 33,843 | Apache-2.0 | [2026-12-08 08:24:06](https://github.com/iOfficeAI/OfficeCLI/commit/95b66e3392a33ec6150cbb2a18b2efaa99cabf76) |

This documentation uses no code from OfficeCLI. [Pipeline call site](https://github.com/lzhs1995/officecli-word-revision/blob/f088992eb269832fccaae68dbb24725b792fbb43/skills/officecli-word-revision/scripts/word_revision_pipeline.py#L274-L279)

### Related research repositories

| Repository | Role and source | Stars | SPDX | Latest commit (UTC) |
| --- | --- | ---: | --- | --- |
| [thesis-refiner](https://github.com/lzhs1995/thesis-refiner) | Manuscript review. Inventories a DOCX and traces claims to evidence. [Source](https://github.com/lzhs1995/thesis-refiner/blob/05f33acfdb57a33f9c8a3b50ce755863c404270e/scripts/workflow.py#L56-L63) | 0 | MIT | [2026-12-05 21:26:00](https://github.com/lzhs1995/thesis-refiner/commit/05f33acfdb57a33f9c8a3b50ce755863c404270e) |
| [clauder-rstudio-workbench](https://github.com/lzhs1995/clauder-rstudio-workbench) | Statistical analysis in a named RStudio session. The [RStudio integration guide](docs/rstudio-integration.md) explains how results enter the document workflow. [Source](https://github.com/lzhs1995/clauder-rstudio-workbench/blob/8a2d0fa52af780abd1bfaf31c369987571ec84fa/skills/clauder-rstudio-workbench/clauder_workbench/mcp_client.py#L219-L227) | 0 | MIT | [2026-12-08 13:16:36](https://github.com/lzhs1995/clauder-rstudio-workbench/commit/8a2d0fa52af780abd1bfaf31c369987571ec84fa) |
| [yang-ppt-framework](https://github.com/lzhs1995/yang-ppt-framework) | Produces editable PowerPoint framework diagrams. [Source](https://github.com/lzhs1995/yang-ppt-framework/blob/846a6066fd2a16fb9430bddd2380185bdfe72bbf/SKILL.md#L21-L25) | 0 | MIT | [2026-12-05 21:26:24](https://github.com/lzhs1995/yang-ppt-framework/commit/846a6066fd2a16fb9430bddd2380185bdfe72bbf) |
| [academic-llm-wiki](https://github.com/lzhs1995/academic-llm-wiki) | Maintains research notes and checks quotations and links. [Source](https://github.com/lzhs1995/academic-llm-wiki/blob/9cd70c99f152b0c6147514bccfe22908988cc458/tools/wiki-lint.py#L138-L143) | 0 | MIT | [2026-12-05 21:26:45](https://github.com/lzhs1995/academic-llm-wiki/commit/9cd70c99f152b0c6147514bccfe22908988cc458) |
| [RUC-thesisdown](https://github.com/lzhs1995/RUC-thesisdown) | Planned bookdown template. Only a status page is published. [Status](https://github.com/lzhs1995/RUC-thesisdown/blob/57a5044b67afbd7beacd10046369e50d559bc7dc/README.md#L5-L11) | 0 | Unspecified | [2026-12-05 20:51:11](https://github.com/lzhs1995/RUC-thesisdown/commit/57a5044b67afbd7beacd10046369e50d559bc7dc) |
| [multi-agent-collaboration](https://github.com/lzhs1995/multi-agent-collaboration) | Coordinates agent handoffs and task ownership. [Source](https://github.com/lzhs1995/multi-agent-collaboration/blob/992b4482785d07379706237338619053c01349d7/scripts/collaboration_profile.py#L40-L48) | 0 | MIT | [2026-12-08 12:59:46](https://github.com/lzhs1995/multi-agent-collaboration/commit/992b4482785d07379706237338619053c01349d7) |

## Citation

If OfficeCLI Academic Word contributes to published work, please cite it:

```text
Lu, R. (2026). OfficeCLI Academic Word (Version 0.1.0.dev5) [Computer software]. https://github.com/lzhs1995/officecli-word-revision
```

```bibtex
@software{Lu_OfficeCLI_Academic_Word_2026,
author = {Lu, Ruipeng},
license = {MIT},
month = oct,
title = {{OfficeCLI Academic Word}},
url = {https://github.com/lzhs1995/officecli-word-revision},
version = {0.1.0.dev5},
year = {2026}
}
```

GitHub's "Cite this repository" button in the sidebar produces the same APA and BibTeX entries from [CITATION.cff](CITATION.cff).

## Star History

[![Star History Chart](https://api.star-history.com/svg?repos=lzhs1995/officecli-word-revision&type=Date)](https://star-history.com/#lzhs1995/officecli-word-revision&Date)

[MIT License](LICENSE) · © 2026 lzhs1995
