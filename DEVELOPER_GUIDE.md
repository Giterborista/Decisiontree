# ELSC questionnaire: complete developer guide

**Release candidate 1.0.0-rc1. Updated 27 November 2026.**

This is the single technical reference for installing, maintaining and preserving the project. The [reader guide](README.md) explains the project and its use without requiring programming knowledge.

## Contents

- [1. Scope and reading order](#1-scope-and-reading-order)
- [2. System architecture and request flow](#2-system-architecture-and-request-flow)
- [3. Complete repository and file inventory](#3-complete-repository-and-file-inventory)
- [4. Installation, local preview and PythonAnywhere deployment](#4-installation-local-preview-and-pythonanywhere-deployment)
- [5. Configuration and data-storage responsibilities](#5-configuration-and-data-storage-responsibilities)
- [6. Questionnaire and output data dictionary](#6-questionnaire-and-output-data-dictionary)
- [7. Branching, grouped screens and navigation](#7-branching-grouped-screens-and-navigation)
- [8. Maintaining English and French without changing logical values](#8-maintaining-english-and-french-without-changing-logical-values)
- [9. Safe maintenance and integrity workflow](#9-safe-maintenance-and-integrity-workflow)
- [10. Verification evidence and environment limits](#10-verification-evidence-and-environment-limits)
- [11. Known limitations and unresolved validation](#11-known-limitations-and-unresolved-validation)
- [12. Provenance and preserved scope](#12-provenance-and-preserved-scope)
- [13. Detailed generative-AI contribution record](#13-detailed-generative-ai-contribution-record)
- [14. Authorship, licences and citation metadata](#14-authorship-licences-and-citation-metadata)
- [15. GitHub review push and public-release procedure](#15-github-review-push-and-public-release-procedure)
- [16. Zenodo workflow and what it contributes to FAIR](#16-zenodo-workflow-and-what-it-contributes-to-fair)
- [17. Release description and handover record](#17-release-description-and-handover-record)

## 1. Scope and reading order

This guide is the technical handover for the English/French ELSC questionnaire, release candidate 1.0.0-rc1. It is self-contained for someone new to the code: it covers operation, every packaged file, deployment, data definitions, maintenance, verification, provenance and the route to a DOI-backed archive. Read `README.md` first for the researcher-facing purpose and interface instructions.

The source snapshot is local. It has not been retrieved from PythonAnywhere, so do not describe it as the exact hosted version until the files have been compared or the team explicitly selects this local snapshot. This documentation consolidation changes supporting material and its links, not questionnaire logic or stored English values.

The user has now authorized pushing a GitHub review copy. The selected target is the existing private `Giterborista/Decisiontree` repository, inspected through the authenticated GitHub connection. It initially contained only a short README. The upload must extend its current branch without discarding that history. This is different from approving an open licence, a public release or a Zenodo deposit. `publication/decisions.json` records those states separately. The initial package upload is now confirmed at commit [`f51caf4`](https://github.com/Giterborista/Decisiontree/commit/f51caf4c1d536660d8298b1dd8e432848d3a7c26). The private branch, all 51 file paths and all Git blob hashes were verified. This record is a verified checkpoint; subsequent metadata-only commits record it. No public release or DOI is claimed.

The two main documents are this guide and the reader README. Two additional `.md` files under `WebPage_Codes_and_Docs/` are the introduction content actually consumed by the existing website; they must not be removed merely to reduce documentation. There are no separate topic READMEs or scattered AI/FAIR/data-dictionary documents.

## 2. System architecture and request flow

The application has a small Flask runtime and an Excel-defined configuration. A Python WSGI host imports the application; importing it loads the English workbook, checks the French pair and builds language-specific in-memory question objects. These objects describe configuration shared across requests. A respondent's language and answers belong to their own browser session.

1. `load_questionnaire()` reads the cached worksheet values and constructs `QuestionNode` and `AnswerOption` objects. Question order and continuation rows are meaningful.
2. `validate_workbook_pair()` rejects incompatible non-display fields and placeholder tokens before French is enabled. Existing tests additionally check native workbook/formula preservation.
3. The root questionnaire route obtains the active language's question objects, evaluates the path/exclusions and renders the screen. Aggregation and menus can collect several question nodes on one screen.
4. An answer POST records question/answer IDs and canonical parameter/value pairs. `stored_text()` retains English fallback text when a translated answer label differs. Free text remains literal.
5. A subsequent request reconstructs the display from the configured graph and session state. Graphviz renders a DOT representation into SVG. It is a system executable, not a Python service.
6. The download action builds an Excel response without writing a server workbook. The explicit server-save action writes an Excel file to the configured output directory.

`localization.py` provides per-request language selection, English-to-French UI text lookup and the paired-workbook checks. `ui_fr.json` stores human labels. The runtime does not call an AI provider, an inventory database or an impact-assessment service.

The report knowledge graph implementation is retained inside the source but `ENABLE_REPORT_KG = False`. The wider working project's supplementary ILCD files and helper prototypes are not dependencies of this packaged runtime. The existing HTML requests Google Fonts, with browser fallback fonts when unavailable.

## 3. Complete repository and file inventory

The following inventory distinguishes executable code from content and preservation records. There are thirteen runtime files in `WebPage_Codes_and_Docs/`; those names stay together for a flat website upload.

### Main files

| File | Purpose |
| --- | --- |
| `README.md` | Complete reader-facing project and interface guide, AI disclosure, limitations and FAIR overview |
| `DEVELOPER_GUIDE.md` | This complete technical handover |
| `VERSION` | Candidate version, currently `1.0.0-rc1` |
| `LICENSE` | Licensing-review status; not yet an open-source grant |
| `CITATION.cff` | JSON-formatted YAML citation metadata; final authors/version/DOI to be confirmed |
| `requirements.txt` | Direct pinned Python runtime dependencies |
| `requirements-lock.txt` | Exact nine Python distributions used for the recorded web-runtime tests |
| `requirements-docs.txt` | Optional ReportLab dependency for rebuilding the English PDF |
| `.gitignore` | Excludes private results, environments, secrets, caches and generated upload folders |
| `.gitattributes` | Text/binary handling for version control |
| `.github/workflows/checks.yml` | Proposed GitHub checks; installs dependencies and runs tests/integrity verification; no automatic publication |

### Thirteen website files

| File | Executable behaviour or content |
| --- | --- |
| `app.py` | Flask routes, workbook loader, path/exclusion logic, grouped input, interface templates, DOT graph and Excel exports |
| `localization.py` | Request-local language, UI translation lookup and EN/FR workbook validation |
| `ui_fr.json` | French UI and selected derived-value display labels |
| `Questionnaire.xlsx` | Canonical English question/rule configuration |
| `Questionnaire_FR.xlsx` | French display configuration with preserved English logical fields |
| `intro.md` | English introduction content consumed by the runtime |
| `intro_FR.md` | French introduction content consumed by the runtime |
| `Overview.png` | English introductory graphic |
| `Overview_FR.png` | AI-assisted French graphic |
| `Feedback_form.xlsx` | Blank English feedback form |
| `Feedback_form_FR.xlsx` | Blank French feedback form |
| `ELSC_Project_UI.pdf` | Replacement English interface guide, excluding obsolete access instructions |
| `ELSC_Project_UI_FR.pdf` | Supplied French interface guide |

### Launch and configuration helpers

| File | Purpose |
| --- | --- |
| `deployment/run_local.py` | Loopback-only preview; debug off; allows local HTTP cookies only for this preview |
| `deployment/wsgi.py` | Production import wrapper; requires a private signing secret, retains secure cookies and selects a private output directory |
| `deployment/pythonanywhere_wsgi.py.example` | Template to adapt in the host's actual private WSGI configuration |
| `deployment/.env.example` | Environment variable names and instructions; not a real secret and not automatically loaded |

### Data and authoring material

| File | Purpose |
| --- | --- |
| `data/questionnaire.en.json` | English cached worksheet values and parsed graph, generated from the authoritative workbook |
| `data/questionnaire.fr.json` | French equivalent, preserving canonical logical values |
| `data/questionnaire.schema.json` | Structural contract for those two generated JSON files |
| `data/user_guide.en.json` | Structured editable source for the existing replacement English PDF, retained without a separate Markdown document |
| `examples/synthetic_answers_and_outputs.json` | Clearly fictional partial-session input and readable/structured output representations |
| `authoring/questionnaire_editor.py` | Optional original desktop editor and CLI validator; GUI requires an untested PySide6 installation |
| `authoring/questionnaire_fr.json` | Retained French wording reference; not read by the website |
| `authoring/feedback_fr.json` | Retained feedback-form wording reference; not read by the website |

### Maintenance scripts and tests

| File | Purpose |
| --- | --- |
| `scripts/build_flat_upload.py` | Copies and checks the thirteen runtime files into a generated flat `upload/` directory |
| `scripts/build_user_guide.py` | Rebuilds the replacement English PDF from `data/user_guide.en.json`; optional ReportLab needed |
| `scripts/compare_deployed.py` | Read-only comparison with files independently retrieved from the host |
| `scripts/export_questionnaires.py` | Regenerates worksheet/graph JSON without writing or recalculating the XLSX sources |
| `scripts/generate_example.py` | Creates the synthetic example through actual grouped Flask submissions |
| `scripts/verify_release.py` | Checks source/payload hashes, derivative freshness, citation metadata, selected credential patterns, documentation links and Graphviz |
| `scripts/make_archive.py` | Builds a verified ZIP and a whole-archive checksum; does not publish |
| `tests/test_bilingual.py` | Original fifteen EN/FR regression tests |
| `tests/test_release.py` | Eight checks for source integrity, derivatives, synthetic output, real graph rendering, production wrapper, citation and publication safeguards |

### Machine-readable review and verification records

| File | Purpose |
| --- | --- |
| `publication/decisions.json` | Records GitHub push authorization separately from unresolved public release/licensing decisions |
| `publication/zenodo-metadata.draft.json` | Detailed draft software-deposit metadata; not an active root `.zenodo.json` |
| `verification/ENVIRONMENT.json` | Actual tested interpreter, dependency and Graphviz versions |
| `verification/ISOLATED_ENVIRONMENT.json` | Exact offline-seeding method and its online-installation limitation |
| `verification/SOURCE_SNAPSHOT.json` | Original relative source paths, SHA-256 values and exclusions |
| `verification/MANIFEST.json` | Current candidate payload hashes, excluding itself and generated/private state |

Generated `upload/`, private `user_outputs/`, `.venv/`, caches and local `.git/` state do not belong in the release ZIP. The project-deliverable draft is stored outside the Git repository for team review. The historical documentation is retained in a separate backup ZIP outside the revised upload package.

## 4. Installation, local preview and PythonAnywhere deployment

Run commands from the extracted release root. Runtime files are local; no OpenAI account, AI service, API key, Excel desktop application or database is required to operate the questionnaire. Initial dependency installation needs access to a package index unless suitable wheels are already available. Google Fonts are requested by the existing HTML; the application remains usable with fallback fonts when unavailable. Graphviz is required for the decision-tree image.

### Install the environment

The recorded reference environment is CPython 3.13.5, Flask 3.1.0, openpyxl 3.1.5 and Graphviz 14.0.2 on macOS. The Python lock file records the installed dependency versions; it is not an operating-system or binary-wheel archive. The GitHub workflow tests Python 3.13 on Linux and has now [completed successfully](https://github.com/Giterborista/Decisiontree/actions/runs/46040175771), including dependency installation and release verification. The recorded macOS environment remains a separate reference environment.

```bash
python3.13 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements-lock.txt
dot -V
python -m unittest discover -s tests -v
python scripts/verify_release.py
```

Install the Graphviz system package if `dot` is missing (`brew install graphviz` on macOS; `sudo apt-get install graphviz` on Debian/Ubuntu). The Python package named graphviz is not a replacement for the `dot` executable used by this application. Preserve the environment record when using another Graphviz version and check the rendered graph.

### Local preview

```bash
python deployment/run_local.py
```

Visit `http://127.0.0.1:5000`. This launcher binds only to loopback, disables debug mode, and permits cookies over local HTTP for this preview. It generates a temporary secret if none is supplied. Restarting with a new secret invalidates old session cookies. For a different local port use `--port 5001`.

Do not run the original `app.py` directly for public hosting: its historical development entry point and fallback secret are preserved in the source snapshot. The supplied production WSGI entry point requires a private secret, keeps secure cookies enabled and places explicit server saves in a non-static output directory.

### PythonAnywhere: full release deployment

1. Upload/extract the complete release into a private application directory, for example `/home/YOUR_USERNAME/ELSC-Questionnaire-v1.0.0-rc1`. Keep the relative directories in this release. For a files-only upload see the next section.
2. Create a PythonAnywhere virtual environment with the selected Python version and install `requirements-lock.txt`. Set that environment in the Web tab. Confirm `dot -V` in the same hosting environment; if absent, resolve Graphviz availability before expecting graph images.
3. Generate a new private secret locally in the hosting console:

   ```bash
   python -c 'import secrets; print(secrets.token_hex(32))'
   ```

   Keep the result in the private hosting configuration, not in the release, shared documentation or Git. The shell environment used by a console is not automatically the environment of a PythonAnywhere web worker.
4. Adapt `deployment/pythonanywhere_wsgi.py.example` in the Web tab's actual WSGI configuration. Set the release path and provide `FLASK_SECRET_KEY` before the import. Optionally set `ELSC_OUTPUT_DIR` to an absolute private writable location. Reuse the previous private secret only when intentionally preserving existing session cookies.
5. Use HTTPS. Keep secure cookies enabled. Click Reload in the Web tab and inspect the error log if startup fails. Do not run Flask's development server to expose a PythonAnywhere application.
6. Perform the acceptance checks below. Back up the output directory according to the project's approved retention arrangements.

Official guidance: [PythonAnywhere Flask configuration](https://help.pythonanywhere.com/pages/Flask/) and [reloading a web application](https://help.pythonanywhere.com/pages/ReloadWebApp/).

### Files-only upload to the existing application

```bash
python scripts/build_flat_upload.py
```

This creates an `upload/` directory containing the same thirteen runtime filenames, all at one level. Upload its files, not the folder, into the existing `app.py` directory. `ui_fr.json` sits beside `localization.py`. Keep the existing private WSGI configuration and secret; ensure that it imports this `app.py`, sets a real secret before import, disables debug and directs server outputs to a private writable location. The original application's output fallback is its application directory when `../user_outputs/` is absent. Create the private `user_outputs` directory or set `questionnaire.USER_OUTPUTS_DIR` in WSGI. Click Reload.

The thirteen files are listed in `scripts/build_flat_upload.py`. Neither Git nor Zenodo is required to run the website. The flat upload does not contain the handover documentation, so retain the complete release separately.

### Acceptance checks

- Open the introduction, switch ENG/FR, verify the image, and start the questionnaire.
- Submit a choice and free text, switch language, and verify that submitted values are preserved. Submit the current screen before switching: unsubmitted fields are not saved by the language button.
- Exercise single choice, multiple choice, grouped questions, back navigation and topic navigation on an active path.
- Check the decision tree and both languages' downloadable feedback forms and guides.
- Download results and use the separate server-save action. Verify French readable text and English canonical parameter/preset values in the appropriate output fields. Confirm that synthetic server saves go only to the private output directory, then remove those test files.
- Check the error log and the treatment of confidential/free-text information before use with real respondents.

### Recovering the exact deployed version

This candidate was assembled from local project files, not downloaded from PythonAnywhere. To confirm the historical website, retrieve its runtime files into a separate local directory. Retain private configuration and respondent outputs in a separate controlled backup. Compare runtime files without modifying either copy:

```bash
python scripts/compare_deployed.py /path/to/retrieved/runtime/files
```

The English guide is an intentional release replacement and is expected to differ from the historical guide. Record other differences and decide which snapshot represents the project deliverable before publishing. Never insert the production secret into this package.

## 5. Configuration and data-storage responsibilities

The provided production wrapper is the supported entry point for this preservation package. The original app source remains byte-identical, including its historical development fallback and direct debug launcher; do not expose that launcher as a public service.

| Setting | Behaviour |
| --- | --- |
| `FLASK_SECRET_KEY` | Required by the production wrapper; supply a private stable random value of at least 32 characters before import; do not commit it |
| `ELSC_OUTPUT_DIR` | Optional absolute private output path; wrapper default is the release's `user_outputs/` directory |
| HTTPS and secure cookies | Production wrapper retains secure-only cookies; the local loopback preview alone permits HTTP cookies |
| PythonAnywhere WSGI path | Must point to the extracted release root, then import `deployment.wsgi.application` |
| Graphviz executable | `dot` must be visible to the actual worker environment |
| `ENABLE_REPORT_KG` | Preserved as false; do not advertise the report graph as an active feature |

The `.env.example` file describes names but is not loaded by a dotenv library. Console environment variables are not automatically web-worker variables on PythonAnywhere. Set them in the host's private configuration before import. `wsgi.py` creates/selects the output directory and explicitly assigns the runtime's `USER_OUTPUTS_DIR`; the flat original runtime otherwise falls back to its own application directory if `../user_outputs/` does not exist.

Decide who can read the private output directory, how backups are protected and how long responses are retained. Those organisational decisions are not implemented by merely writing a path. The signed browser cookie is unencrypted; confidentiality, consent and real-study use require separate review. No actual respondent dataset, production key or private hosting configuration is included in this package.

## 6. Questionnaire and output data dictionary

### Authoritative files and derived representations

`WebPage_Codes_and_Docs/Questionnaire.xlsx` is the canonical English configuration and `Questionnaire_FR.xlsx` is the paired French presentation. Both retain the worksheets `Initial_set_of_questions` and `Report_Knowledge_Graph`. The latter is preserved but its interface feature is disabled. No respondent answers are contained in these blank questionnaire configurations.

The application uses openpyxl with `data_only=True`. It reads stored formula results rather than recalculating Excel formulas. Preserve formula text and cached values, especially for identifiers. A spreadsheet library can remove caches on save even when a formula looks unchanged. Work on copies, recalculate with a compatible engine if intentionally changing formulas, and check the resulting parsed question/answer identifiers before deployment.

`data/questionnaire.en.json` and `.fr.json` contain a schema version, language, source filename and SHA-256, cached worksheet values (headers and numbered rows), start question, question order and the application's parsed question objects. These files are regenerated by `python scripts/export_questionnaires.py`. They are inspectable derivatives, not alternate runtime inputs or substitutes for the XLSX formulas, validation or styling. `data/questionnaire.schema.json` documents their structural contract. JSON preserves nulls and numeric values; no new ontology or community-standard mapping is claimed.

### Initial_set_of_questions columns

| Column | Meaning in this snapshot |
| --- | --- |
| `Q_uuid` | Retained source identifier; the current runtime navigates with `Q_ID`, not this UUID |
| `Q_ID` | Question identifier such as `Q1`; starts a question block; continuation rows can be blank |
| `Assessment standard` | Retained authoring/classification field; not read by the current questionnaire loader |
| `Database selection` | Retained authoring/classification field; not read by the current loader |
| `Contextual information` | Retained authoring/classification field; not read by the current loader |
| `Reporting requirements` | Retained authoring/classification field; not read by the current loader |
| `Report_Knowledge_Graph` | Report-term references; retained although the report graph feature is disabled |
| `Main topic` | Retained authoring topic; the UI uses `Displayed_Topic` |
| `Displayed_Topic` | Human-readable topic label; translatable |
| `Information_on_Displayed_Topic` | Topic explanation; translatable |
| `Question` | Question wording; translatable |
| `Type_of_answer` | Internal answer-type and grouping/menu instruction; preserve in English |
| `A_ID` | Answer identifier; preserve stored values and workbook formula/cache behaviour |
| `Possible_answer` | Displayed answer wording, possibly with explanatory paragraphs; translatable |
| `Next Q_ID` | Next question identifier or end marker; drives branching |
| `Parameter_connected_to` | Retained authoring association; not read directly by the current loader |
| `Displayed_Parameters` | English parameter names listed in the UI; preserve exactly |
| `Parameters` | Canonical English parameter key attached to an answer or continuation data point |
| `Default_modelling_presets` | Canonical value, methodological code or input marker used by logic and storage; preserve exactly |
| `Exclude_Answer_if_Default_modelling_presets` | Values that disable an answer; parsed as an internal preset set |
| `Warning_message_Answer_if_Default_modelling_presets` | Human-readable explanation for an unavailable answer; translatable |
| `Exclude_Question_if_Default_modelling_presets` | Values that cause the question to be skipped |
| `Message_for_Text` | Text-input prompt/placeholder; translatable while retaining bracketed parameter tokens |
| `Information_on_questionnaire` | Question help and examples; translatable |
| `Notes Francesco` | Retained authoring notes; not a respondent answer field and not interpreted by the runtime; review before public redistribution |

Only the seven fields marked translatable above may differ between the paired questionnaire workbooks. Startup checks compare other cached cell values, sheet order/dimensions, headers and bracketed tokens. The packaged regression tests additionally check workbook formula, cached-value, native-package and style preservation. Preserve tokens such as `[Object of analysis]` verbatim; their content is an internal key even in French sentences.

Rows are ordered. A row with `Q_ID` starts a question block. Rows carrying an answer ID and answer text create options. Other rows can add data points to the preceding option or update a block's grouping/help fields. Therefore filtering blank `Q_ID` rows or sorting the worksheet changes meaning. See `load_questionnaire`, `parse_preset_list` and `collect_aggregated_chain` in `app.py` for the executable interpretation, including ranges and normalization.

### Parsed graph and canonical values

Question objects include `question_id`, display `text`, normalized `type_of_answer`, optional `aggregate_range`, help fields, displayed parameters, report terms, exclusions, ordering and answer objects. Answer objects include `answer_id`, display `text`, `next_qid`, `parameter`, `preset`, continuation `data_points`, exclusions, help and displayed parameters. French objects also retain English `canonical_text` for fallback storage; English objects use their own text when no canonical override is present. JSON set-valued fields are serialized as sorted arrays; question and answer order is retained.

The English keys/presets are local controlled vocabulary, not claimed international standards. A choice displayed as `Produit` is stored as `Object of analysis = Product`. Primary and derived display labels can be French while the stored value remains English. Strings entered by respondents remain unchanged, including accents, decimal conventions or uncertainty statements. Text input is not a universal typed numeric/unit-validation system.

### Session representation

| Field | Purpose |
| --- | --- |
| `language` | `en` or `fr`; browser-session preference |
| `current_qid` | Active question identifier, or null at completion |
| `history` | Ordered triples: question ID, answer ID, and that submission's parameter/value pairs |
| `answers_log` | Ordered parameter/value pairs used for exports; multiple selections can create repeated keys |
| `presets` | Stored values used by branching/exclusion logic |
| `nav_index`, `chain_stack` | Existing navigation and grouped-screen state |
| `last_saved` | Existing timestamp for in-session progress; does not prove an explicit server file was saved |

These fields reside in a signed, unencrypted cookie by default. Session-cookie size limits and browser retention apply. The session is not a durable respondent database. A mapping such as `selection_map` keeps the latest value per parameter, while the ordered log/history can retain repeated entries; do not infer a one-value-only schema from that mapping.

### Output workbook

| English sheet | French sheet | Content |
| --- | --- | --- |
| `Questionnaire review` | `Réponses au questionnaire` | Readable study snapshot and question/answer/note review |
| `Structured parameters` | `Paramètres structurés` | Parameter, selected value, source question, value type and explanatory comment |

Structured parameter names, controlled preset values and value-type labels (`Free text`, `Selected answer`, etc.) remain English. Source questions/comments and human column headings follow the chosen language. Consumers must account for localized worksheet names and headers. Identifiers are not renamed during translation. Respondent free text is not translated.

Explicit server saves use a commissioner-derived filename and a Zurich timestamp with second precision. The original filename collision behaviour is unchanged; simultaneous saves with the same prefix within a second can target the same name. Download responses do not create a server workbook. The supplied WSGI wrapper controls a private output directory; generated examples in this release are clearly synthetic and contain no real study responses.

### Feedback forms

The paired forms retain worksheet names, question identifiers, validation structures and numeric rating scales. French display and dropdown text are translated. Translated categorical responses would require a documented cross-language mapping before combining actual feedback datasets. No completed feedback forms, raw respondent results or pilot evaluation statistics are included.

## 7. Branching, grouped screens and navigation

Read the executable functions in `app.py` alongside the dictionary. `Q_ID` rows start question blocks; answer IDs with text create options; continuation rows can add preset/parameter data points or update help/grouping. A sparse worksheet is therefore a sequential configuration, not a table whose blank IDs may be filtered away. Reordering rows can change meaning.

`normalize_qid`, `parse_preset_list`, `parse_displayed_parameters` and `parse_report_terms` interpret source fields. The loader normalizes menu/multiple/text types and retains aggregation instructions. `get_current_question` applies question exclusions, `collect_aggregated_chain` builds grouped screens, and the root route handles menu branches and individual/multiple answers. `compute_active_path`, `compute_path_length` and the topic-navigation logic derive the current path and available topics from submitted choices and presets.

`history` records question/answer IDs and values. `answers_log` retains ordered parameter/value entries and can contain repeated keys; a derived `selection_map` keeps the latest value for a key. These structures serve different purposes. Do not replace the ordered log with a simple dictionary without testing multi-answer and backward-navigation behaviour.

Language switching is a separate POST to `/language`; only `en` and `fr` are accepted. It retains submitted state but does not submit or preserve unsent fields from the current screen. Reset preserves the language setting while clearing questionnaire progress. Browser clients have separate language preferences; the application does not mutate a global active language for all users.

Validation of a grouped screen is not transactional in the preserved source: early parameter values can enter the existing log before a later required-field error prevents the full history update. This is a known defect, not a guaranteed atomic operation. The included synthetic example submits every required field on the grouped screen. A future fix should validate/stage the complete group before committing state and should be covered by tests for both failed and successful submissions.

## 8. Maintaining English and French without changing logical values

Keep the paired XLSX files synchronized in structure, identifiers, rules, formulas and caches. The seven permitted display columns are enumerated in section 6. `Displayed_Parameters`, `Parameters`, `Default_modelling_presets`, answer types and exclusion fields stay English. Bracketed placeholders are internal keys and must remain exact even in French prose.

French answer objects retain canonical English fallback text through `canonical_text`/`stored_text()`. The application selects French labels for presentation but builds the stored values from canonical presets or English fallback text. Selected derived labels are translated by known parameter/value combinations. Free-text values are not generally translated; the display helper checks the relevant answer history to avoid treating a literal free-text answer as a controlled label.

Runtime interface labels come from `WebPage_Codes_and_Docs/ui_fr.json`. French introduction content and localized downloads have explicit file paths. The root catalog must stay beside `localization.py` for flat uploads. The authoring JSON wording references are documentary inputs, not a live translation database and not a complete automated workbook-rebuild pipeline.

For an English wording change, inspect whether the same source string is used more than once, update all corresponding French display cells, retain every number/threshold/example and token, and obtain appropriate bilingual LCA review. Run paired validation, derivative regeneration and the regression suite before replacing the deployed files.

Adding another language requires implementation work: extend the supported-language validation, workbook/model selection, UI catalog selection, intro/image/guide/feedback download paths and tests. The current code has explicit French branches; adding a language button or copying one XLSX file alone is insufficient. Design a per-language catalog/path registry only when introducing that extension, without renaming canonical fields.

### Optional editor and wording references

`questionnaire_editor.py` is copied from the original desktop editor. Its read-only CLI validator can run with the normal runtime dependencies:

```bash
python authoring/questionnaire_editor.py --validate WebPage_Codes_and_Docs/Questionnaire.xlsx
```

It reports the three existing exclusion-reference warnings described in the known limitations. The GUI requires PySide6, which is not included in the web runtime or its lock file. Its GUI, saving/round-tripping and exact PySide6 version were not validated for this candidate. Do not round-trip the authoritative workbook without testing formula caches and branching in a disposable copy.

`questionnaire_fr.json` and `feedback_fr.json` preserve the available French wording references. They are not read by the website and are not a complete reproducible history of the translation authoring tools. The website reads the paired XLSX files and the root runtime `ui_fr.json`. Update those actual runtime sources when maintaining a release; editing these authoring references alone has no effect on the website.

## 9. Safe maintenance and integrity workflow

Work on a copy or a new Git branch. Treat the XLSX files and application source as the authority for behaviour; JSON derivatives and sample outputs are generated evidence. The existing reference snapshot deliberately identifies copied files as byte-identical. If intentionally changing them, record the modification in the next version's provenance rather than overwriting an old baseline claim to make a check pass.

```bash
python scripts/export_questionnaires.py
python scripts/generate_example.py
python -B -m unittest discover -s tests -v
python scripts/verify_release.py --write-manifest
python scripts/verify_release.py
python scripts/build_flat_upload.py
python scripts/make_archive.py
```

Refresh the manifest only after reviewing intended changes. Normal verification compares the complete payload, including documentation, against that manifest. Generated uploads, environments, private output directories and Git internals are excluded. The archive builder uses the manifest's file list, checks ZIP CRC and each file's SHA-256, then writes a separate checksum for the whole ZIP.

The replacement English PDF has editable structured source in `data/user_guide.en.json`. Its blocks retain the previously supplied English guide's title, sections and paragraphs. Install the optional documentation dependency and run `python scripts/build_user_guide.py` to rebuild it. Review PDF layout after editing and refresh hashes. No new PDF build is needed merely to read the package.

After deployment, check the actually hosted paths and worker environment. When comparing a historical host with this release, the replacement English PDF is an intentional difference; other differences require a decision about the intended archived snapshot.

## 10. Verification evidence and environment limits

Date: 27 November 2026. Candidate: 1.0.0-rc1. These results describe the local candidate, not the current PythonAnywhere instance.

### Executed checks

| Check | Result and scope |
| --- | --- |
| Existing bilingual regression suite | 15 tests passed; covers 42 questions in EN/FR, all 119 individual answer-option submissions, stored-value equivalence, selected navigation/language scenarios, downloads, localized exports, explicit server save and workbook native-structure preservation |
| Added release suite | 8 tests passed; copied-source integrity, derived JSON, citation/version consistency, synthetic example, real Graphviz rendering in both languages, production wrapper's secret requirement/private output directory and French introduction, no automated publishing workflow |
| Combined suite | 23 tests passed in 4.629 seconds in the offline-seeded isolated environment. Command: `python -B -m unittest discover -s tests -v` |
| Derived-data JSON Schema | Both language exports validated against `data/questionnaire.schema.json` using jsonschema 4.23.0 in the reference environment. The core runtime does not require jsonschema |
| Authoring CLI validation | 42 questions; the three pre-existing exclusion warnings are retained and listed below |
| English PDF | Three pages rendered with Poppler and visually reviewed during initial assembly; no clipped or overlapping text observed. Its editable source was subsequently consolidated into `data/user_guide.en.json`; the existing PDF bytes were retained |
| Flat deployment copy | Thirteen files copied and SHA-256 checked with no subfolders |
| Release integrity | `scripts/verify_release.py` checks recorded source hashes, current payload hashes, deterministic data/example regeneration, limited credential patterns and real Graphviz availability |
| Archive integrity | `scripts/make_archive.py` verifies CRC and per-payload SHA-256 in the created ZIP; a separate `.zip.sha256` identifies the whole archive |

The synthetic example initially omitted required fields on a grouped screen. That exposed an existing partial-update behaviour, now documented under known limitations. The example was corrected to submit the full grouped screen and the combined suite then passed. No runtime logic was changed to conceal that observation.

After consolidation into the two main guides, the combined suite was rerun: all 23 tests passed in 4.313 seconds. The added documentation verification checks the guide set and local links/anchors. A temporary rebuild from the structured English-guide source reproduced the text of all three existing PDF pages; the packaged PDF bytes were left unchanged. These checks validate the documentation reorganisation and helper compatibility, not an independent scientific or live-browser review.

### Confirmed GitHub Linux check

The [workflow run](https://github.com/Giterborista/Decisiontree/actions/runs/46040175771) for commit `eb031ef1528ca0501fb186a7cbd63ffa338b5e43` completed successfully. The job reported success for Graphviz installation, installation of the recorded Python dependencies, the test command and release-payload verification. This is network-enabled Linux evidence in addition to the original offline-seeded macOS checks. It does not establish that the current PythonAnywhere deployment matches the package or complete the independent browser/scientific/translation reviews. This metadata-only documentation update records that verified checkpoint; it does not retrospectively change the referenced commit.

### Environment and reproducibility limits

The test environment was an initially empty CPython 3.13 virtual environment populated offline from the exact nine distributions listed in the lock file. It does not use `--system-site-packages`; each copied distribution file was checked against the reference file. `ENVIRONMENT.json` and `ISOLATED_ENVIRONMENT.json` record versions and the method. Dependencies themselves are not bundled in the release.

An ordinary online pip installation could not retrieve packages from the configured or public index in this execution environment, including an explicit public-index attempt. A successful new online installation was therefore not established by the local environment. Subsequently, the network-enabled GitHub Linux workflow successfully completed its recorded dependency-install step, tests and release verification; that separate evidence is recorded below. No global package environment was modified.

The optional PDF rebuild ran with ReportLab 4.4.9 in the bundled documentation runtime; the application needs neither ReportLab nor an AI service at runtime. Graphviz 14.0.2 was used for the local graph checks. A different host can produce different graph layout/font rendering without changing the branching logic.

### Preserved warnings and gaps

- Worksheet row 60: undefined `C1` exclusion preset.
- Worksheet row 70: undefined `C1` exclusion preset.
- Worksheet row 19: `Report_for_Internal_use` exclusion references a preset defined only later.
- Input placeholder `[objecj]` remains unchanged.
- Incomplete grouped submissions can partially update the answer log before later validation fails; see `DEVELOPER_GUIDE.md#11-known-limitations-and-unresolved-validation`.
- Current hosted files/private configuration have not been retrieved or compared.
- Interactive browser layout, live hosting and end-to-end acceptance with an independent person remain unverified. Flask test-client results and SVG rendering are not substitutes for those checks.
- Scientific validity, standards conformity, independent French ACV translation review, complete authorship and public licensing are not established by these tests.

Publication-mode verification is expected to report pending decisions while this candidate remains local. That is a review status, not a failed runtime test.

## 11. Known limitations and unresolved validation

This candidate preserves the local application logic. The following points delimit its evidence and should remain visible in later releases.

1. The current PythonAnywhere files and private hosting configuration have not been retrieved. Source hashes prove local copy integrity only. Use `scripts/compare_deployed.py` after obtaining the intended deployed files.
2. Automated tests do not establish methodological validity, conformity with ISO/ILCD, user comprehension, independent French translation validation or performance with real respondents. No completed pilot dataset is included.
3. Answers are stored in signed, unencrypted browser cookies; large histories are limited by browser-cookie size. This is not durable cross-device storage. Resetting or losing the session can remove in-progress answers. The `Last saved` label concerns session progress and must not be confused with explicit server-file saving.
4. The original source's default development secret and direct debug entry point remain preserved. Use `deployment/wsgi.py` for production: it requires a private secret, keeps secure cookies enabled and directs outputs to a private folder. The runtime has not undergone an independent security assessment. In particular, rich workbook text is rendered as trusted HTML, so authoring/import access to questionnaire files must be controlled.
5. Existing exclusion-reference warnings are retained: undefined `C1` references at worksheet rows 60 and 70, and the `Report_for_Internal_use` reference at row 19. The literal `[objecj]` input-placeholder typo at row 107 is also preserved. They were not silently reinterpreted during localization or packaging.
6. The report knowledge graph is disabled. Supplementary ILCD workbooks and unused helper modules from the wider working directory are not runtime dependencies and are outside this release's verified scope.
7. The loader reads cached Excel formula results. Saving through a library or incompatible spreadsheet engine can invalidate caches or identifiers. The optional editor GUI is supplied as source but not verified for this candidate; use disposable copies for any edit.
8. Changing language preserves submitted answers; unsubmitted textarea/radio state can be lost on navigation. Free text is intentionally not translated. Structured export headings and sheet names are localized, so downstream programs cannot assume only the English names.
9. Explicit server-save filenames use commissioner and second-level timestamps. Collision handling and retention/access controls are not a respondent-management system. These are existing behaviours, not newly guaranteed preservation features.
10. The old English PDF with obsolete access instructions was excluded. The replacement guide documents current controls without retaining old access details. The French PDF is retained as supplied. Screenshot/browser-layout review and live hosting acceptance checks must be recorded separately from Flask test-client results.
11. Long-term preservation identifiers, a public licence and confirmed complete contributor metadata are pending. The package records measures towards FAIR practice; it is not certified or claimed fully FAIR.
12. An incomplete grouped-screen POST can append values to the existing answer log before a later required-field check rejects the screen, while its history is not fully committed. This was observed while preparing the synthetic example. The example now submits all fields on the grouped screen. The source behaviour is preserved and requires a separate fix/validation before claiming atomic validation of grouped submissions.

## 12. Provenance and preserved scope

This candidate was assembled on 27 November 2026 from the user's local `Decision-Tree-and-Questionnaire` project. It is a release of the working bilingual web application and its questionnaire authoring references. It is not a wholesale archive of every historical research file, autosave, helper prototype or account configuration.

`verification/SOURCE_SNAPSHOT.json` records the relative source and destination of copied files and their SHA-256 values. Existing app.py, localization.py, UI translations, EN/FR questionnaires, introductory content, images, feedback forms and the French guide were preserved byte for byte. Existing bilingual tests and the optional questionnaire editor were retained. The English guide was intentionally excluded because it contained obsolete login instructions and old access details; only its hash and the reason for exclusion are retained. Its replacement is generated from the new `data/user_guide.en.json` by `scripts/build_user_guide.py`.

The existing October 2026 `upload/` directory is a deployment subset, not independent provenance. The source snapshot was taken from `WebPage_Codes_and_Docs/`. The actual hosted files have not been compared. File modification times are not used as proof of validation or release publication.

New material consists of release documentation, launch/configuration examples, tests for those additions, derived JSON exports, a synthetic example, checksums, citation/publication drafts and a proposed CI workflow. These additions do not change the preserved questionnaire logic. Machine-readable representations are generated from the packaged authoritative files and can be regenerated with the included scripts.

The wider project's assessment-standard helper, ILCD visualization helper, supplementary ILCD requirements workbook and experimental knowledge-graph assets were excluded because the current web runtime does not import them and the report graph feature is disabled. This avoids presenting untested research material as required deployment inputs. They remain in the original local working project. A separate software/data release can be prepared if they become part of a validated workflow.

No real respondent exports, completed feedback forms, personal session-cookie captures, production credentials, access tokens, private WSGI settings, browser profiles or scientific standards documents are intentionally included. Original questionnaires may contain authoring notes and attribution metadata; review their public redistribution as part of the rights check. Source materials' legal provenance is not established merely by possession in the working directory.

The original temporary scripts used for image generation and French workbook authoring were not retained as authoritative repository files. The surviving translation wording references are included, but editing those JSON references alone does not rebuild a workbook. PNG images are retained as the available figure sources. This limitation is stated rather than replacing missing historical records with reconstructed claims.

`verification/MANIFEST.json` records the current candidate's payload hashes. `scripts/verify_release.py` checks them, source-copy integrity, derived data and synthetic example consistency. `scripts/make_archive.py` verifies the manifest before creating a review ZIP with a common top-level directory. Checksums demonstrate byte integrity; they do not provide a DOI, independent certification, an external signature or proof of scientific correctness.

## 13. Detailed generative-AI contribution record

### Disclosure for this release candidate

Generative AI was used to assist development and documentation of the ELSC questionnaire. In the retained development conversation, OpenAI coding-assistant tools generated and revised parts of the bilingual implementation, proposed French ACV translations, prepared automated regression checks, and assisted deployment packaging. An OpenAI image-generation tool produced the French overview graphic from the existing overview. AI also assisted the preparation of the release documentation and project-deliverable draft dated 27 November 2026.

The user supplied the project, its questionnaire and intended workflow, specified that French text must preserve the original meaning, and required English identifiers, modelling presets and stored controlled values to remain unchanged. The available evidence does not establish the origin or authorship of every earlier source-code or questionnaire component. This disclosure therefore does not attribute the entire project to either AI or a single person.

### Recorded scope

| Component | AI assistance evidenced in the retained development record | Human review status |
| --- | --- | --- |
| Bilingual application | Display localization, per-session language selection, canonical answer handling, export labels and package layout | User defined behaviour; final code and data-handling approval remain project-team responsibilities |
| French wording | Questions, answers, examples, explanations, warnings, introduction and interface terminology | Drafted to retain source meaning; independent bilingual LCA-expert validation is not established by automated tests |
| French overview | Image generation/editing based on the original overview; French caption wording | Original graphic's provenance and publication rights still need confirmation |
| Guides and documentation | French guide, replacement English guide, README, deployment instructions and deliverable draft | Supplied for human review; obsolete access instructions omitted from the new English guide |
| Validation scripts | Regression checks, integrity comparisons, synthetic examples and archival packaging | Results concern tested software behaviour, not scientific correctness or standards compliance |

### Tools, dates and retained records

Known tools are OpenAI Codex/ChatGPT coding-assistant capabilities and the OpenAI image-generation tool. Exact model identifiers, backend model revisions and a complete prompt transcript are not retained as independently verified release artifacts. They are not reconstructed or guessed. The local bilingual source files have October 2026 modification dates; this preservation candidate was assembled on 27 November 2026. File timestamps are not a complete development history.

Translation wording references are retained under `authoring/`. Existing runtime code and workbook bytes are linked to the source snapshot by SHA-256 records in `verification/SOURCE_SNAPSHOT.json`. The original temporary workbook/image authoring scripts and the complete AI conversation are not included; the packaged runtime is independent of those tools. Original editable source for the supplied raster figures was not established beyond the retained PNG files.

### What the validation establishes

Automated tests compare EN/FR identifiers, branching fields, stored choices, representative navigation, renders, downloads and exports. Workbook preservation checks compare formula/cache/style and non-display content. These tests can detect structural or behavioural regressions in their coverage. They cannot prove semantic equivalence of every translation, methodological validity of all recommendations, user comprehension or compliance with ISO/ILCD requirements. The release verification record states what was run and what remains unverified.

No AI service is called by the deployed application in this candidate. Respondent answers are processed by the Flask application; they are not automatically sent to an AI provider by this runtime. Future modifications must be checked separately.

Before publication the project team should confirm this disclosure, complete contributor attribution and decide whether any additional development records can appropriately be retained. Do not claim human scientific validation solely because AI-generated tests passed.

## 14. Authorship, licences and citation metadata

The draft citation identifies Francesco Barilli with Empa affiliation, as supported by the supplied project context. This does not establish a complete author/contributor list or sole ownership. Confirm the people and institutions entitled to attribution, author order, individual roles and any available ORCIDs before publication. Do not add a guessed ORCID, grant identifier or project number.

No public reuse licence has been selected. The root `LICENSE` is a review-status notice and grants no open-source licence. A proposal for institutional review is MIT for original software and CC BY 4.0 for original questionnaire/documentation content. Check the rights in the figures, translated content, original authoring notes and any reused methodological text independently. If different terms apply to different files, record the scope clearly and provide the full applicable licence texts. This package does not make that decision on behalf of the project owner.

Third-party runtime software is installed from the user's package environment; its code is not vendored into the archive. Preserve the terms accompanying Flask, openpyxl and their dependencies. Graphviz is a separate system tool; review its own distribution terms when redistributing binaries. ReportLab is optional for rebuilding the English PDF. PySide6 is optional for the supplied editor GUI and is not part of the tested web runtime. No scientific standards text or supplementary ILCD database is licensed by the project-level notice.

The supplied PNG overview and its AI-assisted French adaptation require a provenance/rights decision. The disclosure of AI assistance does not resolve rights or determine authorship. Review the public contact address embedded in the current interface and guides as part of the publication decision.

For initial publication, choose the approved licence(s), replace the review notice with actual licence text(s), add their identifiers to citation/Zenodo metadata, and update `publication/decisions.json` with the team's confirmations. The publication-mode verification deliberately fails while those confirmations are pending. A local archive is useful for review even while public licensing remains unresolved.

### Citation file maintenance

`CITATION.cff` is ordinary JSON-formatted YAML, valid for CFF's human/machine-readable metadata model. The candidate version must match `VERSION`. Confirm the complete contributor list, author order and affiliations; add only verified ORCIDs. Add the actual version DOI and actual release date only when issued/published. The copyright holder is not inferred from the citation author list.

The draft Zenodo metadata is not active root `.zenodo.json`. If later using both `.zenodo.json` and `CITATION.cff`, note that Zenodo gives `.zenodo.json` precedence. Keep one intentional metadata authority and update identifiers/version descriptions consistently. An optional final licence field must accurately describe the intended scope; do not call a mixed-code/content package simply MIT without explaining which files use which terms.

## 15. GitHub review push and public-release procedure

The user has authorized a GitHub push. The target is the existing **private review repository [Giterborista/Decisiontree](https://github.com/Giterborista/Decisiontree)**, because licences and full contributor attribution have not been finalized. Account connection and permission to create/write the repository are required. No access token should be requested in chat, stored in this repository or included in logs. A local Git commit is not proof that a remote push succeeded; record the confirmed repository URL and commit after reading the remote state.

Selected existing repository: `Giterborista/Decisiontree`; its name and private visibility are retained. Suggested description: English/French Excel-configured Flask questionnaire for preliminary life cycle assessment goal and scope, with reader/developer documentation and preservation records. Suggested topics: `life-cycle-assessment`, `lca`, `acv`, `questionnaire`, `flask`, `research-software`, `fair4rs`. Use the connected personal account unless the user specifies an authorised institutional owner. Do not promise a support period or service lifetime that has not been agreed.

The first upload used the connected GitHub Git-data API because native Git transport could not resolve the host in the execution environment. The remote tree matched the local Git tree exactly. The upload extended the original initial commit on `main`; no force-push or visibility change was used. The local preparation commits have a separate history from the remote API-created commits; clone the remote repository for future synchronized Git work rather than assuming the preparation branch has identical commit ancestry.

The workflow in `.github/workflows/checks.yml` only installs dependencies and runs checks on GitHub. It has read-only contents permission and does not deploy the website or publish a release. A successful execution is now confirmed in the verification section. If a check fails, distinguish network/environment issues from changed application behaviour and retain relevant evidence.

### Before a public release or Zenodo publication

1. Confirm the complete authors and affiliations, approved code/content/graphic terms, and whether the local or retrieved hosted snapshot is the intended output.
2. Review scientific claims, French wording, author notes and contact information, real-response exclusions, data handling, the known grouped-submission issue and this AI disclosure.
3. Replace the licensing-review notice with approved full licence terms and record their scope. Set the actual final version consistently in metadata and documents. Do not set confirmation flags merely to silence a verifier.
4. Re-run tests and verification, review the exact Git diff/file list, refresh the manifest and archive, and obtain the intended public-release approval.
5. Make the agreed repository public only when authorised. Connect the public repository from the Zenodo account before creating the named GitHub release. Zenodo's documented GitHub integration cannot ingest a private repository.
6. Inspect the resulting Zenodo record, licence/creator metadata, files and assigned version DOI. Record the actual repository URL and DOI; do not infer them from a reserved name or draft upload.

`scripts/verify_release.py --publication` is a public-release readiness check. Private review-push authorization is recorded separately and does not automatically approve the public licence or grant redistribution rights. The current review notice makes that check report pending items. This is deliberate status information, not a failure of the runtime tests.

The official project-deliverable draft is retained outside the repository for team review. Its final version should cite the exact approved archived software version and DOI. Do not publish a draft deliverable automatically as part of a source-code push.

## 16. Zenodo workflow and what it contributes to FAIR

Assessment date: 27 November 2026. Scope: local release candidate 1.0.0-rc1, not the entire historical project or respondent dataset. This is an evidence-based self-description, not FAIR certification. Research software is assessed with FAIR4RS; the questionnaire configuration also needs data-level documentation.

| Area | Evidence in the local candidate | Pending or limited |
| --- | --- | --- |
| Findable | Title/version, draft authors and keywords, CITATION.cff, file map, source hashes | No public DOI, searchable repository record, confirmed full authorship or ORCIDs. Version-specific citation must be finalized after publication |
| Accessible | Downloadable local review ZIP, source files, no AI account needed at runtime, documented installation and access/data-handling behaviour | No archive has been published. Future HTTPS repository access and metadata retention are provided by the chosen repository, not by this local folder |
| Interoperable | Preserved English keys/IDs, paired-language contract, data dictionary, versioned JSON schema, worksheet and parsed-graph JSON, documented output columns and units/examples | Local vocabulary is not a published community ontology. JSON/XLSX availability alone does not establish semantic interoperability or mappings to LCA exchange standards |
| Reusable | Source, setup and dependency records, tests, synthetic example, provenance, AI disclosure, known limitations and production/local launch paths | Public reuse licence, rights review and full contributor record pending. Exact deployed snapshot and independent LCA/translation validation unconfirmed; live hosting/browser acceptance checks remain separate |

### Planned repository arrangement

GitHub will provide version-controlled source and an issue/maintenance route if the team elects to maintain it. Zenodo will preserve a named release and supply a version DOI. One software record containing the complete release is proposed initially. A separately maintained questionnaire can receive its own linked record later if independent citation/versioning is useful. The running PythonAnywhere site is an additional access point; preservation must not depend on keeping that account active.

Use the version DOI for the exact release supporting the deliverable. If a concept DOI is available, it can identify the evolving project, but must not replace the version DOI when reproducibility requires specific files. Populate record metadata with the agreed title, authors/affiliations, version, keywords, description, licences, related project/report identifiers and funder information when actually known. Do not publish placeholder identifiers.

### Respondent data

This release includes blank questionnaire/feedback configurations and a synthetic example. No actual respondent dataset has been prepared for public release. If actual responses are retained as a research output, document their provenance, consent/access conditions, metadata and retention separately. FAIR supports controlled access where necessary; preserving source code does not authorize disclosure of personal or confidential study responses.

### Sources

- [FAIR Principles for Research Software, version 1.0](https://doi.org/10.15497/RDA00068).
- [Introducing the FAIR Principles for research software](https://doi.org/10.1038/s41597-022-01710-x).
- [GO FAIR principles](https://www.gofair.foundation/fair-principles).
- [Zenodo software metadata](https://help.zenodo.org/docs/github/describe-software/).
- [Zenodo versioning](https://help.zenodo.org/docs/deposit/manage-versions/).

These links support the preservation approach; they do not certify this implementation. Review the current repository requirements when publishing.

### Recommended sequence

The simplest connected route is: reviewed GitHub source -> approved public named release -> Zenodo archive/record -> verified version DOI -> final project-deliverable citation. A normal Git commit or push is not a Zenodo publication. Once the integration is enabled, a GitHub release is the relevant archiving event.

Alternatively, upload the verified complete ZIP to a Zenodo software record manually. This can be appropriate when a private review repository is retained or no GitHub maintenance is needed. Fill in the actual approved creator, licence, version, description, keywords and related-project fields. Zenodo permits access conditions on files while metadata remain public. Do not independently duplicate the same public release through both manual and automatic routes without documenting the relationship.

Use a version DOI to identify the exact source snapshot supporting a report. A concept DOI, where available, identifies the evolving collection of versions. Preserve those distinctions in `publication/decisions.json` and `CITATION.cff`. New substantive software versions should receive their own release/version record; read current Zenodo policies before modifying published files or correcting metadata.

### Practical boundary of the FAIR claim

Zenodo can supply persistent identification, searchable and machine-readable metadata, standard download access and version-linked archival records. The deposit still needs the project's accurate metadata, complete files, a permitted reuse licence, provenance, dependency/setup instructions and domain-appropriate structure. The existing JSON/schema/dictionary support inspection and reuse, but they do not create mappings to a community LCA ontology. Neither platform certifies scientific validity, translated meaning, security or a complete FAIR result merely by accepting the upload.

Official operational guidance: [connect a repository](https://help.zenodo.org/docs/github/enable-repository/), [GitHub/Zenodo requirements](https://docs.github.com/en/repositories/archiving-a-github-repository/referencing-and-citing-content), [manual upload and access settings](https://help.zenodo.org/docs/deposit/create-new-upload/), [software metadata precedence](https://help.zenodo.org/docs/github/describe-software/), and [version management](https://help.zenodo.org/docs/deposit/manage-versions/).

## 17. Release description and handover record

The preservation output is the ELSC English/French questionnaire prototype and the material needed to understand, inspect, configure, test and redeploy that local implementation. It includes the authoritative Excel configuration, exact runtime source/assets, a complete reader guide, this detailed developer guide, stable derived JSON with schema, a synthetic example, pinned dependency records, a separate production wrapper, optional original editor/wording references and machine-readable integrity/provenance records.

The runtime asks about preliminary LCA goal and scope. Excel rows determine questions/options, parameter assignments, modelling presets, branching and exclusions; the French pair changes presentation while retaining English logical identifiers and values. The browser session retains submitted state. Outputs are a readable review plus structured parameters in Excel. A Graphviz decision tree makes the configured path visible. The software does not calculate an environmental inventory or impact result and does not establish standards compliance.

The initial handover added safe production/local entry points and a replacement English guide but retained the existing application's logic and original XLSX files. This revision consolidates the documentation into two main guides and keeps the website's two Markdown introduction pages as necessary runtime content. Topic-specific guide files are no longer separately maintained; the corresponding information is in the numbered sections of this document. The deliverable draft and the pre-consolidation package are kept outside the upload repository.

The remaining public-release decisions are actual attribution/rights, scope and version selection, the scientific/translation and hosting checks described above, and the approved public repository/deposit metadata. The package is useful for a private review and technical handover while those points remain open. A confirmed private GitHub push will be recorded separately from DOI/public-release status.

### Handover acceptance checklist

- The recipient can identify the two guides and the thirteen website files without searching old documentation.
- The intended snapshot and every expected difference from the current hosted copy are documented.
- The recipient can install the recorded dependencies and locate Graphviz in a suitable host environment; any online-installation limitation is acknowledged.
- The local/production launch paths, private secret, output directory, HTTPS and cookie behaviour are understood and checked.
- EN/FR interface, grouped input, topic/back navigation, graph, downloads and server save are checked through an appropriate live deployment, separately from unit-test evidence.
- The JSON derivatives match the original workbooks/parser, and the release checksum/archive checks pass.
- The AI contribution, known defects, limits of scientific evidence, author attribution and approved reuse terms are clear.
- A repository URL and version DOI are recorded only after actual creation; the final deliverable cites the approved version.
