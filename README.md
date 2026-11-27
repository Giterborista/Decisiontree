# ELSC questionnaire: reader guide

The Empa LCA Support Center (ELSC) questionnaire helps researchers prepare the initial description of a life cycle assessment (LCA). It asks about the study's purpose, the product, service or organisation being assessed, the intended audience and the main methodological choices. Its purpose is to make that information easier to discuss with an LCA specialist and retain for later work.

**This is release candidate 1.0.0-rc1.** The package preserves a local English/French prototype. It has not been compared with the current hosted PythonAnywhere files. It does not calculate environmental impacts or certify that an assessment meets ISO or ILCD requirements. The report knowledge graph remains disabled. Public reuse terms and the full contributor record are still being reviewed.

This document is for researchers, project reviewers and people using the questionnaire. Installation, code, maintenance, complete data definitions, validation evidence and the GitHub/Zenodo workflow are in the separate [developer guide](DEVELOPER_GUIDE.md).

## 1. What the project provides

The project combines a browser-based questionnaire with an Excel configuration. The configuration contains the questions, answer choices, explanations, examples and rules that determine which question comes next. Earlier choices can make some questions unnecessary or some answers unavailable. This prevents every respondent from having to follow the same fixed sequence.

The current configuration contains 42 question nodes and 119 answer options. These are configuration counts: an individual respondent will normally see only the questions on their own path. Some related questions appear together on one screen.

The questionnaire collects preliminary goal and scope information, including the assessment context and standard, intended application and audience, system definition and boundaries, modelling choices, data limitations, functional unit, reference flow and impact categories. The result is a record of the submitted information for subsequent interpretation and discussion. It is not a completed LCA calculation or an automatically approved study specification.

## 2. Using the questionnaire

Open the deployed website, read the introduction and select Go to questionnaire. The historical /login address redirects to the introduction. This preserved version has no respondent-account login step. A person reinstalling the software should follow the developer guide; no AI subscription, AI API key or Excel desktop application is needed to operate the web questionnaire.

1. Read the current topic, question and any explanations or examples.
2. Enter text, select one answer or select several answers as requested. Some choices require a written explanation.
3. Select Next to submit the whole screen and continue. Complete all required fields, particularly when questions are grouped.
4. Use Back to revisit an earlier screen. Topic navigation provides another way to revisit available parts of the active path; some topics remain locked until earlier answers define that path.
5. At completion, read the answer review and retain an appropriate results copy.

Reset clears the current questionnaire and starts it again. Start Over at completion has the same purpose. Browser zoom can make text easier to read. The current interface has no A+ control or logout button.

### Language

ENG and FR switch the displayed questionnaire and interface between English and French. Submit the current screen before switching: already submitted answers are retained, but unsent text and selections can be lost during navigation. Free text stays exactly in the language in which it was entered.

Internal parameter names and controlled values remain English. For example, a French user sees **Produit**, while the underlying selection remains **Object of analysis = Product**. This lets the interface change language without renaming the internal logic. Parameters visible in the side panel can therefore remain English.

### Side panels and progress

The parameters panel lists parameter names, topics and selections. The selection filter helps find an item in a long list. The decision tree shows questions, answer choices and branching; it can be shown or hidden, moved, expanded, zoomed and recentered. Its labels follow the selected language. The experimental report knowledge graph is not currently shown.

Progress describes advancement along the selected path. It may increase unevenly when one answer satisfies several requirements. **Last saved describes session progress; it does not confirm that a results file was saved on the server.**

## 3. Results and what is stored

At the end, review the submitted answers before choosing an action:

| Action | Result |
| --- | --- |
| Download results | Creates an Excel copy on your device. This action does not create a server workbook. |
| Save results on the server | Explicitly saves an Excel copy in the host's configured output directory for project review. Check the confirmation message. |
| Back | Returns to the questionnaire for further review. |
| Start Over | Resets the questionnaire. Retain any required result copy first. |

The output workbook contains a readable question-and-answer review and a structured parameter sheet. French output has French sheet names and human headings. Structured parameter names, preset values and value-type labels remain English; source questions and comments can follow the selected language. User-entered text is not translated automatically.

In-progress answers are stored in a signed browser cookie. A signature protects against undetected modification; it does not encrypt the contents. Browser settings and cookie-size limits apply. This is not a permanent respondent database, an account-based service or a guarantee that work will resume on another device. Discuss confidential information, access and retention arrangements with the project team before using the prototype for a real study.

The header provides downloadable interface guides and blank feedback forms in the selected language. Fill in the feedback form while testing and use the contact address displayed in the application to return it. The preservation package contains blank forms and a fictional example, not real respondents' completed assessments.

## 4. Which files are for readers and which are software?

There are only **two project guides** in this release: this reader guide (`README.md`) and `DEVELOPER_GUIDE.md`. Markdown is formatted readable text. The separate project-deliverable draft is kept outside the Git/Zenodo upload package for project-team review.

The website itself needs thirteen files, all beside its `app.py`. English and French versions count as separate files:

| File or pair | Contains | Is it program code? |
| --- | --- | --- |
| `app.py` | Website behaviour, branching, answer handling and result generation | Yes |
| `localization.py` | Language selection and checks that the paired questionnaires preserve logic | Yes |
| `ui_fr.json` | French buttons, headings and other interface labels | No; structured text/configuration |
| `Questionnaire.xlsx`, `Questionnaire_FR.xlsx` | Questions, answers, help and rules connecting them | No; editable configuration containing logic |
| `intro.md`, `intro_FR.md` | Text shown on the introduction page | No; the website's own content, retained inside its runtime folder |
| `Overview.png`, `Overview_FR.png` | Introductory illustrations | No |
| `Feedback_form.xlsx`, `Feedback_form_FR.xlsx` | Blank downloadable feedback forms | No |
| `ELSC_Project_UI.pdf`, `ELSC_Project_UI_FR.pdf` | Downloadable instructions for questionnaire users | No |

The two `intro.md` files are website content, not additional reader/developer documentation. The release's two-guide rule refers to project documentation; these two runtime Markdown files must remain for the existing website to work. The developer guide makes this distinction explicit and lists every remaining file.

Other folders contain installation helpers, tests, machine-readable questionnaire copies, maintenance scripts, authoring references and publication/integrity records. They let a future developer check and reinstall the project. They are not documents that an ordinary respondent must read. `LICENSE` states the current reuse-permission status, `CITATION.cff` records the preferred citation, and `VERSION` identifies this candidate.

## 5. Authorship, citation and reuse

The current draft citation identifies Francesco Barilli with Empa affiliation. The complete contributor list, author order and rights holder still require confirmation. The verified private review repository is [Giterborista/Decisiontree](https://github.com/Giterborista/Decisiontree). No ORCID, grant number or DOI has been invented. Use the confirmed version-specific Zenodo DOI when the approved release is eventually published.

The current `LICENSE` is a review notice, not a grant of open reuse rights. MIT for original code and CC BY 4.0 for original questionnaire/documentation content are proposals for institutional review. Graphic rights and third-party terms must also be checked. Uploading a private review repository does not settle these decisions or create a DOI.

## 6. Generative AI disclosure

Generative AI assisted implementation of the bilingual interface, French ACV wording, automated checks, documentation and release preparation. An OpenAI image-generation tool produced the French overview based on the original graphic. The user supplied the project, its intended workflow and the requirement to preserve meaning and internal English identifiers/values.

The retained evidence does not establish the origin of every earlier component, the exact model revisions or a complete prompt history. They are not guessed. The AI-assisted tests establish aspects of software behaviour in their coverage; they do not independently validate every scientific recommendation or prove that every French sentence is equivalent. The full contribution record and validation limits are in the developer guide. The running questionnaire does not automatically send answers to an AI service.

## 7. What has been checked and what remains

The initial release check ran 23 automated tests, including EN/FR behaviour, all 119 individual answer-option submissions, exports, source-file preservation, language switching and real Graphviz rendering. The subsequent [GitHub Linux check](https://github.com/Giterborista/Decisiontree/actions/runs/46040175771) also passed dependency installation, tests and release verification. This is evidence of tested behaviour, not proof of all possible answer combinations, scientific validity or effectiveness with researchers.

Important existing limitations remain. The hosted website has not been compared with this local snapshot. Three exclusion-reference warnings and a literal placeholder typo are preserved. Browser cookies limit the size and durability of progress. Incomplete grouped-screen submissions can partially update the answer log before a later required-field error rejects the screen. The developer guide documents these issues and the separate live-hosting, security, translation and scientific checks still needed. They were not silently repaired in an archival copy.

## 8. Why GitHub and Zenodo are both useful

GitHub holds the files for inspection and future maintenance. Zenodo can preserve a named release, describe it with searchable metadata and assign a persistent DOI for citation. This allows someone to find and retrieve the preserved version even if the demonstration website later closes. A DOI and a running website are different things: the archive preserves files; a host runs the service.

| FAIR principle | What Zenodo contributes | What this project must supply |
| --- | --- | --- |
| Findable | A DOI and searchable record | A useful title, authors, keywords, version and related project information |
| Accessible | A record and retrievable files with stated access conditions | The complete approved package and clear access arrangements |
| Interoperable | Machine-readable repository metadata | Documented questionnaire structures, stable identifiers, formats and any needed community mappings |
| Reusable | A place to preserve the described release | Approved licences, instructions, provenance, dependencies, tests and known limitations |

**Zenodo helps make the project FAIR; depositing a ZIP does not establish complete FAIR compliance.** The package already contains structured JSON representations and documentation, but its local parameter vocabulary is not claimed to be a shared LCA ontology. Public licences, confirmed contributor metadata, a DOI and independent scientific/translation review remain distinct decisions or activities.

The complete package has been uploaded to the private [Giterborista/Decisiontree](https://github.com/Giterborista/Decisiontree) review repository. All 51 file paths and Git blob hashes were checked against the local release. `publication/decisions.json` records the verified upload checkpoint; public licensing and Zenodo publication remain separate decisions. For GitHub-to-Zenodo automatic archiving, the approved repository must be public and connected before creating the named release. An approved manual Zenodo deposit is an alternative. No Zenodo record or DOI is claimed until it is actually created.

Official references: [GitHub/Zenodo archiving](https://docs.github.com/en/repositories/archiving-a-github-repository/referencing-and-citing-content), [Zenodo repository connection](https://help.zenodo.org/docs/github/enable-repository/), and [FAIR Principles for Research Software](https://doi.org/10.15497/RDA00068).
