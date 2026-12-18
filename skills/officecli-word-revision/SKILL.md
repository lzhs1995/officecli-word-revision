---
name: officecli-word-revision
description: Revise journal manuscripts with native Word tracked changes or format doctoral theses with institution-specific styles, sections, headers, page numbering, TOC, captions, and cross-references using OfficeCLI and Microsoft Word. Use for academic DOCX revision, Zotero-preserving edits, dissertation formatting, or repeatable Word QA workflows.
---

# OfficeCLI Academic Word

## macOS 自动化故障：优先执行规则

用户已明确授权自动处理时，必须沿用该授权并执行[macOS TCC 自动恢复规则](references/macos-tcc-zotero-word.md)，不得再次把同一个 Automation 开关或确认问题交给用户。先按实际发送方核查，再按已授权范围自动恢复；TCC.db 备份/重置是有证据的恢复动作，不是普通文稿流水线的隐含动作。多个 agent 只保留一个恢复执行者，其余继续离线工作；Claude 持续失效时沿既有授权切换 supervisor 单 agent，不停整个任务。实际原生操作未通过前，不得把“已记录规则”“权限条目存在”或“退出码0”称为恢复成功。

Use the `wordrev` CLI for document production. First identify the scenario; do not mix content revision and thesis-wide formatting in one write job.

## Scenario Routing

- `manuscript_revision`: journal papers, proposals, or reports that require native Word insertions/deletions, an accepted copy, Zotero fields, or immutable statistical-result traceability. Read [manuscript-revision.md](references/manuscript-revision.md).
- `thesis_format`: doctoral-thesis page layout, styles, sections, headers/footers, page numbering, TOC, captions, cross-references, footnotes, and reference-list layout. Read [thesis-format.md](references/thesis-format.md). When `profile=ruc-doctoral-2026`, also read [ruc-doctoral-2026.md](references/ruc-doctoral-2026.md).
- `academic_clean_build`: build a clean empirical manuscript `.docx` (and optional synchronized `.pdf` in a fresh empty directory) directly from Markdown with native OOXML pure-black three-line tables (`1.5 pt` top/bottom, `0.75 pt` header rule, preserved empty edge cells, adaptive font step-down preventing negative widths on 9+ column tables), `assets/code_to_prose_checklist.template.json` verification, and full-archive `document/header/footer/_rels` + `officecli validate` delivery gates (`scripts/build_academic_docx.py` and `scripts/validate_academic_docx.py`).

Use separate sequential jobs when both are needed: finish and approve content revisions first, then format the accepted document.

When a manuscript's accepted abstract, keywords or bibliography has specialized
formatting, use the optional [source-bound paragraph roles](references/manuscript-source-roles.md)
contract. It checks the exact content source and each selected paragraph's
formatting; the shared body, table, caption and object checks still apply.
Use its role-only apply entry for an already accepted minimal layout repair.
Source-bound selected text remains immutable; real Zotero Refresh changes need
a separately reviewed binding before final native Word/PDF acceptance.

For whole-thesis integration, read [全文统稿指南](references/full-thesis-formatting.md) and
[规则来源矩阵](references/ruc-rule-sources.json). Distinguish the supplied institution snapshot,
project requirements and engineering choices. A new page does not by itself require a new section;
figure-only/table-only pages can be appropriate. Do not automatically enforce unresolved interpretations.

Use the opt-in [thesis integrity contract](references/thesis-integrity.md) to bind content blocks,
section properties, captions, footnotes and bibliography to a read-only check. Anchor real objects rather
than matching their text in a list of figures. Its PASS is scoped structural evidence, not native pagination,
Zotero Refresh, linguistic correctness of sorting keys or author review. For electronic appendices read
[发布策略](references/electronic-appendices.md); real thesis attachments are outside the public examples.

## Common Workflow

1. Create or inspect a schema 2.0 job using [job.schema.json](references/job.schema.json). Existing schema 1.0 manuscript jobs remain valid.
2. Keep `notebooklm` set to `disabled` and `statistics.allow_execution` set to `false`.
3. Audit before any layout write:

```bash
wordrev audit --job /absolute/path/job.json --resume
```

4. Review the audit and resolve ambiguous style or section mappings. Then build the clean layout candidate:

```bash
wordrev layout --job /absolute/path/job.json --resume
```

5. Build and verify. Native tracked revisions are compiled only for `manuscript_revision`, or when thesis `output.tracked_formatting=true` is explicitly requested.

```bash
wordrev build --job /absolute/path/job.json --resume
wordrev verify --run-dir /absolute/path/run-dir --resume
```

6. Inspect the generated PDF and key-page contact sheet. The contact sheet automatically includes the title/body opening sample, the last page, and both sides of each landscape run; add other required pages with 1-indexed `visual_qa.touched_pages`. Never overwrite the source or an existing final delivery.

For manuscripts without an explicit venue style guide, read [generic-journal-layout.md](references/generic-journal-layout.md). New manuscript jobs opt in to this policy through `publication_layout`; legacy jobs remain unchanged until the field is added deliberately.

## Guardrails

For theme fonts, native PDF glyph checks, inherited story indents and equation metadata,
read [rendering and handoff evidence](references/rendering-and-handoff-evidence.md).

For macOS PDF export read [mac-word-pdf.md](references/mac-word-pdf.md).
`scripts/word_pdf_service.py INPUT.docx OUTPUT.pdf` and the thesis adapter share
one service and OS lock. Render byte-identical copies inside Word's own sandbox,
then validate and publish without overwriting. A timeout retains the owned
staging and pending state; do not auto-close or retry an uncertain operation.
OfficeCLI version policy is separate from Word PDF export.

### macOS Zotero/TCC recovery

When Word shows Zotero controls but the controls do nothing, or when reading a protected `~/Documents` path (including symlinks targeting it) raises `Operation not permitted` (`EPERM`), read [macos-tcc-zotero-word.md](references/macos-tcc-zotero-word.md). Full Disk Access, `Documents` folder access, and Automation (Apple Events) are separate permissions; resolve `realpath`, check prior successful reads in the same host process tree, and run 1–2 spaced read-only retries (`1–3 s`) on the sanctioned path before attributing a single transient `EPERM` to a missing macOS System Settings (`TCC`) grant. Test the native Zotero route on a safe copy and preserve field-count evidence. If a targeted `tccutil reset AppleEvents` fails, use only backed-up per-user TCC recovery as a last resort; never delete TCC data automatically and never claim that a Terminal `-1743` probe alone diagnoses Zotero.

- In `manuscript_revision`, treat the source DOCX as the only format master. In `thesis_format`, the selected versioned institution profile is the format authority while the source remains the content authority.
- Serialize native operations sharing the same Word application or Zotero word-processor integration, and serialize writes to the same document. Use the registered resource ticket and the shared native OS lock for the bounded native transaction. A lock timeout remains a failure with owner/path/wait diagnostics; it never authorizes a concurrent native writer. Frozen-file review and preparation with separate outputs can proceed while another task owns the desktop resource. Zotero Web API/library operations are a separate resource scope; they do not grant concurrent Word integration or permission to change a citation set while its native refresh is in progress. Independent API reads and unrelated NLM/offline work are not globally serialized by this rule; follow the operation-specific validation in references/operation-concurrency.md.
- Word helper scripts must address the owned document explicitly and must not bring Word to the foreground with application-level `activate`. A timeout is recorded as return code 124 and terminates the launched process group before the phase fails.
- Run read-only QA in parallel only after the DOCX hashes are frozen.
- Preserve Zotero fields as live `ADDIN ZOTERO_ITEM CSL_CITATION` fields; never type an author-year citation as a substitute. Do not use Computer Use, screenshots, or cliclick to operate Zotero or Word. OfficeCLI and zotero-mcp cannot mint ADDIN fields. Create a live bibliography only with Word+Zotero.dotm `ZoteroAddEditBibliography`, then `ZoteroRefresh`. `ZoteroRefresh` cannot create a bibliography from nothing. Accept fields only after a structure audit (`pass==true`), never by grepping `ZOTERO_BIBL`.
- Do not invoke NotebookLM. Local notes may document requirements, but they do not authorize a NotebookLM call.
- Do not launch R, Stata, Python analysis, or model estimation. Consume `analysis_manifest.json` and stable result keys only.
- On macOS, refresh Word fields and export the authoritative PDF through the script-driven Microsoft Word AppleScript adapter; do not use Computer Use or rely on `officecli refresh` for DOCX. If Word Apple Events are unavailable, fail the Word-fidelity gate and optionally emit a separately labelled LibreOffice compatibility preview.
- Treat `view issues` as a review queue. Never delete blank paragraphs, breaks, or section boundaries solely because they are reported as issues.
- Use `--resume` so unchanged phases remain cached.
- For `publication_layout` jobs, absent an explicit width rule, `table.fit_mode` defaults to `content`: native Word AutoFit to Contents after font/indent normalization. Save its geometry and native execution evidence; OOXML/flextable autofit alone is insufficient. Inspect long intervals and descriptive-table continuation in the PDF.
- The clean layout candidate must equal the **accepted** content, not a composite containing old deleted paragraphs/tables. Tune pagination on this candidate before compiling native revisions.
- Statistical manifests must enumerate every consumed artifact with `path` and SHA-256. Missing hashes fail closed; legacy jobs may use a versioned sidecar, never an unverified skip.
- A Zotero VBA launcher returning is not Refresh completion. Keep the owned document open until an update is observed, verify all dynamic fields, and inspect any modal/timeout before resuming. Record CSL disambiguation display changes separately from non-citation content.
- QA reports must name their coverage: full row/column/key sets, units, fields, and cross-section terminology. File integrity, original-model convergence, bootstrap finite estimates, replicate-level convergence, semantic test cases, and causal assumptions are separate statuses.
- After changing the pipeline, adapter, schema, or profile, treat older manifests and benchmarks as historical evidence until current implementation fingerprints have completed `build` and `verify`. Scope acceptance claims precisely: distinguish a synthetic fixture from a real chapter, and a repeated-source batch from heterogeneous chapters.
- Treat `run_manifest.json` command ranges as global half-open indexes: `commands[command_start_index:command_end_index]`. Do not infer a phase failure from commands outside that range.
- A nonblank PDF is not visual acceptance. When `publication_layout` is present, the adapter must return a passing `publication_layout_qa` based on the final Word-rendered PDF, including object-page narrative checks.
- Resolve actual typography, not just style names. A style can inherit a different size through `basedOn`; do not clear direct formatting until the intended effective font is known. A user-approved `format_contract` binds body/table/caption typography and object count to final-file QA.
- For new or revised Chinese manuscript jobs, explicitly populate `format_contract` before writing: table Chinese uses SimSun, Latin letters/numbers use Times New Roman; use the user's or audited mother's point size, not a past project's hardcoded size. Apply `han-left-nonhan-right`: cells containing Han are left-aligned; Latin/numeric-only cells are right-aligned, including headers. Mixed-language cells retain script-specific fonts. A thesis profile or explicit user rule takes precedence.
- Use the current job's approved body/table size; a previous manuscript's 10.5 pt is not a universal thesis setting. Cover all selected tables, including unchanged rows of a touched descriptive table. Record exceptions only for actual diagram carriers, never for uninspected old numerical tables.
- Table zero indentation must override both character units and length units explicitly. Deleting `firstLineChars` can inherit a two-character indent that Word materializes on save. Test after Word accepts/saves, not only in pre-render XML.
- For the RUC doctoral-thesis profile, apply the explicit table alignment rule: every table paragraph has first-line and hanging indent 0; Han-dominant content is left-aligned; Latin/digit-dominant content is right-aligned, including headers; mixed cells follow the Han-left rule. Re-run the validator after Word round-trip and inspect the Word PDF.
- Parse `w:b`/`w:bCs` values: an element with `val=0`, `false` or `off` means false. Never use element existence as the bold state or automatically bold all table headers.
- Word can remove redundant `w:jc` on save. Validate resolved paragraph alignment (including style inheritance and Word's left default), not element presence. In cumulative redlines, a fully row-deleted old table must not interrupt the accepted-view caption binding to its replacement. `tblGridChange` supports an ID but not author/date attributes; keep authorship on the associated format revisions and manifest, never invent invalid XML.
- Bind every table/figure to its actual caption: table caption above, figure caption below unless the user's format authority says otherwise. Caption text being present on a page is not a placement check. Count diagram carrier tables as figures, not data tables.
- The pipeline's shared final table/format gates are mandatory when configured; project adapters may add checks but cannot bypass them. Preserve negative mutation fixtures for inherited font size, Word-roundtrip indent, bold=false, wrong cell alignment, and missing/misplaced captions.
- Confirm clean-copy revision count independently in OOXML, including `pPr/rPr/rPrChange` on the last paragraph mark. OfficeCLI's revision query and Word bulk acceptance may omit that edge case. PDF export must hide revision display as well as disable revision printing; a gray review gutter or formatting balloon fails visual acceptance.
- After native content-fit, check the final Word PDF for atomic numeric tokens, long confidence intervals and formulas. A reported split not reproduced in the current PDF is not authority to change widths. For explicitly bounded decimal-result tables, use `scripts/rendered_numeric_qa.py` and retain negative split-token fixtures; never concatenate PDF lines to conceal splitting. Report the exact covered tables and manually inspect uncovered ones.
- Wording/field QA must enumerate document, footnotes, endnotes, headers and footers, not just body paragraphs. Evidence classes remain separate: structure, visual rendering, numeric source agreement, execution reproduction and methodological validity. Passing one does not establish the others.

See [workflow.md](references/workflow.md) for cache invalidation and failure recovery.

For chapter-scale native closeout and shared Word ownership, read [Native document closeout evidence](references/native-closeout-evidence.md). Keep document QA separate from full statistical reproduction and retain the controlling workflow's authorized dual/solo mode. This reference does not enable NLM inside a Word revision job.


For theme fonts, native PDF glyph checks, inherited story indents, equation metadata and shared handoffs, read [rendering-and-handoff-evidence.md](references/rendering-and-handoff-evidence.md).

## 按操作划分跨工具并发

见[操作并发与验证边界](references/operation-concurrency.md)。Word/Zotero 串行指原生应用及引文插件事务，不是所有独立 API、NLM 和离线工作的全局串行命令；复用已验证容量，未测组合先实测。
