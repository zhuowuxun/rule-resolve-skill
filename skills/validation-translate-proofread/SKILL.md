---
name: validation-translate-proofread
description: Primary user-facing validation delivery workflow. Translate and proofread validation Excel workbooks in AI Translation Studio. Use when the user wants the “翻译+校对” half of validation work for `.xlsx` workbooks with `cn_name`, `cn_desc`, `cn_notes` and preallocated `en_name`, `en_desc`, `en_notes` columns. Pair with `standardize-validation-rules`; do not treat `validation-proofread` as a third peer workflow.
---

# Validation Translate Proofread

## Positioning
Validation should feel like two user-facing workflows only:

- `standardize-validation-rules`: standardize the Chinese validation workbook first
- `validation-translate-proofread`: translate, proofread, QA, and export the bilingual output

`validation-proofread` still exists, but only as a project-only helper for already-created `va*` projects. It is not a third peer entry point.

## Core Rules
- Work in `~/Documents/翻译软件` for local scripts unless the user explicitly points to another AI Translation Studio checkout.
- Default API is `http://192.168.10.89`. If `192.168.10.89` is unreachable or AI Translation Studio readiness is not confirmed, stop and ask the user to confirm the platform API base URL. Do not silently fall back to `127.0.0.1`.
- Do not change the platform-global active model silently. Google Translate must already be active before translation starts, or `--activate-google` may be used only after explicit user confirmation.
- Do not overwrite the user's original workbook. Export a new `_translated.xlsx` plus a `_translated_report.json`.
- Bind the project to the API base that creates or owns it. If the project is on `http://192.168.10.89`, keep translation, replacement, proofreading, DB backup, `check_and_fix.py`, status changes, and export on 10.89. Do not use a local backend/DB to proofread or repair that remote project ID.
- Use the local active database at `backend/instance/translator.db` only for local API projects or when the user explicitly says to use the local backend.
- Back up the database before repair passes or manual SQL changes under `output/env-backup/`.
- When `--api-base` points to a non-local platform such as `http://192.168.10.89`, DB backup, note-only replacement scope checks, and `tools/validation/check_and_fix.py` must run on that remote platform via `--platform-ssh`; never run local DB tools against a remote project ID.
- Treat project dictionaries as authoritative.
- If the workbook has not been standardized yet, run `standardize-validation-rules` first unless the user explicitly wants a raw translation pass.
- `validation note replacement` is note-only. It may apply only to chunks whose Excel header is `cn_notes` and must not touch `cn_name` or `cn_desc`.
- If the backend service code does not enforce note-only scoping, enforce it manually and patch the service before future runs.
- Validation translation must create exactly one AI Translation Studio project per workbook. Do not split one workbook into separate `main` and `notes` projects just to isolate `validation note replacement`; the backend replacement flow must scope that dictionary to `cn_notes`.

## Expected Dictionaries
Use these dictionaries when present:

- Translation dictionaries: `专业名称翻译`, `software翻译`
- Replacement dictionaries: `基础字符校对`, `validation校对`
- Note-only replacement dictionary: `validation note replacement`
- Product variants in `software翻译` must be split into exact source terms. Do not use a generic product entry that collapses CRM/OA variants; keep spaced and unspaced variants when source workbooks use both forms, for example `孚盟云 CRM` / `孚盟云CRM` -> `Fumasoft CRM` and `孚盟云 OA` / `孚盟云OA` -> `Fumasoft OA`.

Look up dictionary IDs from `backend/instance/translator.db`; do not assume IDs are stable. Typical current IDs are:

- `专业名称翻译`: `1`
- `基础字符校对`: `2`
- `software翻译`: `5`
- `validation校对`: `6`
- `validation note replacement`: `7`

## Workbook Intake
Inspect the workbook before creating a project:

```bash
./backend/venv/bin/python - <<'PY'
from openpyxl import load_workbook
p = "INPUT.xlsx"
wb = load_workbook(p, read_only=True, data_only=True)
for ws in wb.worksheets:
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    print(ws.title, ws.max_row, ws.max_column, headers)
wb.close()
PY
```

For standard validation workbooks, translate source columns `cn_name`, `cn_desc`, and `cn_notes`; export should populate adjacent `en_name`, `en_desc`, and `en_notes`. Do not translate `uuid`, `vid`, `created`, or already-English columns.
If an `Email` sheet exists, also translate `cn_subject` and `cn_body` into `en_subject` and `en_body`. Keep existing Chinese subjects unchanged in `cn_subject`; only fill the English target columns.
Because AI Translation Studio selects source columns by column index across every sheet, temporary upload copies may intentionally blank non-source cells whose column index collides with a source column on another sheet, such as `Sequences.created` sharing the `cn_notes` column index. Empty source chunks created from those intentionally blank cells must not count as translation failures, but real non-empty source chunks must all be translated before replacement/proofreading/export.
If the same source header appears at different column indexes across sheets, include every actual source column index in the one project upload instead of failing or splitting projects. The temporary upload copy must blank cells where those selected column indexes point to non-source headers on other sheets, so fields such as `vid`, `name`, `desc`, or `created` are not translated accidentally.

## Workflow
1. Confirm platform translation readiness before creating any project.
   Check `/api/health`, `/api/settings/model`, active Google Translate model config, required dictionaries (`专业名称翻译`, `software翻译`, `基础字符校对`, `validation校对`, `validation note replacement`), and `rule-resolve` preflight with `--google-smoke`. `/api/health` alone is not enough because the backend can be alive while Google Translate credentials, dictionaries, or server-side Google egress are unusable.

2. Confirm Google Translate is the active provider.
   Query model settings. If another provider is active, stop and ask the user to switch it in the platform. Do not call the model activation API silently, because that changes global platform behavior and affects manual UI translation.

3. Start the backend if needed.
   Start a local backend only for local API projects. For `http://192.168.10.89`, use the running remote backend and SSH for remote DB/script work; do not start a local backend as a proofreading fallback.

4. Back up the database.
   Example: `output/env-backup/translator_before_<project>_translate_validation_<date>.db`.

5. Create one translate project through the API.
   Use `source_type=xlsx`, `workflow=translate`, `target_lang=EN`, and one `source_col` list containing the indices for `cn_name`, `cn_desc`, and `cn_notes` when present. Attach the translation dictionaries and the combined replacement dictionary set (`基础字符校对`, `validation校对`, `validation note replacement`). `validation note replacement` must be scoped by backend `check_flow.py` so it only touches chunks whose Excel header is `cn_notes`.
   Before upload, sanitize a temporary copy of the workbook when selected source column indices collide with non-source headers on other sheets. For example, if `Actions.cn_notes` shares a column index with `Sequences.created`, blank the non-source `created` data in the temporary upload copy only. Never modify the user's standardized source workbook for this workaround.
   Before creating the project, verify `backend/services/check_flow.py` contains the `validation note replacement` note-only guard. If it does not, stop and ask for the platform/backend to be updated. Do not create separate `-main` / `-notes` projects as a workaround.

6. Translate all chunks.
   Call `/api/translate/<project_id>/translate-all` with `{"force": false}`. If a Google batch hits a transient auth error but fallback finishes with `errors: []`, continue.
   If only a small subset of chunks fails with a transient Google auth/server error, retry `translate-all` with `force=false` before failing the run; the platform skips already translated chunks, so this safely fills only missing translations without duplicating work.
   If `translate-all` returns `502`, times out, reports any `errors`, translates `0` chunks, or translates fewer chunks than the project created, stop immediately. Report the project ID(s) and do not run replacement, proofreading, or export.
   Delete the newly created platform project on translation failure unless `--keep-failed-project` is explicitly used for debugging.

7. Apply replacement dictionaries.
   Preferred path: ensure `backend/services/check_flow.py` skips `validation note replacement` unless header is `cn_notes`, then call `/api/proofread/<project_id>/batch-replace-all`.
   If service scoping is unavailable, run replacement in narrower code that excludes the note-only dictionary for non-note chunks.

8. Run validation proofreading.
   Use the existing skill/script on the same backend that owns the project. For 10.89, pass `--platform-ssh dx@192.168.10.89 --platform-root /opt/Aitrans` or set `AI_TRANSLATION_PLATFORM_SSH`; if password-based SSH is required, configure the shell wrapper explicitly, for example `AI_TRANSLATION_SSH_COMMAND='sshpass -e ssh -o StrictHostKeyChecking=no'`.
   ```bash
   ./backend/venv/bin/python -m py_compile tools/validation/check_and_fix.py
   ./backend/venv/bin/python tools/validation/check_and_fix.py <project_id> --repair
   ./backend/venv/bin/python tools/validation/check_and_fix.py <project_id>
   ```
   The final check must report zero issues, or only documented non-blocking false positives.
   If the first repair pass reports fixed chunks but the immediate verify is not clean, run a bounded second/third repair+verify pass on the same platform before failing. Do not create another project for repairable proofreading residue.

9. Manually sample high-risk rows.
   Always read representative title, description, and note chunks:
   - rows with CVE, disclosure dates, URLs, endpoint paths, versions, and reference blocks
   - AI application vulnerability rows
   - industrial-control / OT rows
   - long `Sequences` descriptions
   - protected sandbox notes
   - software names without exact `software翻译` dictionary hits
   If the user flags the note column, compare current `cn_notes` / `en_notes` against historical validation projects in `backend/instance/translator.db` before repairing. Use exact historical matches first; for near-identical note templates, adapt the historical wording narrowly instead of trusting a fresh machine translation.

10. Run independent delivery QA.
   - Apply the validation standardization skill's opening-sentence standard to each action and scenario in both languages: the first sentence must identify the specific behavior and target on its own. Compare the title and original description; when the title is too general, extract supported distinguishing details from the original description and keep background afterward. Do not substitute vague `relevant files` for a known object, infer a file type, or alter technical evidence. Check repeated rows as well; if the source cannot identify the target clearly, highlight the affected description cell(s) yellow and report the sheet, row, UUID and uncertainty for user confirmation.
   - Proofread all distinct English descriptions, including human edits, for spelling and sentence grammar. In particular, flag `varaint` as a likely misspelling of `variant`; review articles and noun order around file variants, e.g. `a variant of the Noodle RAT remote access trojan`. Never alter names, paths, parameters, commands, or URLs during prose fixes.
   - Inspect every host-command description for incomplete openings and placeholder text in both languages. The bundled audit blocks delivery on leading `草稿`, `通过这种方式`, `Draft`, `In this way`, or `In this rule` in a host-command description; compare the title and source before repairing, and preserve technical evidence. Review all distinct descriptions rather than treating a warning-free sample as a full proofread. The report includes the total warning count and whether its warning preview was truncated.
   - The audit also flags an explicit discovery month later than the stated activity end month. Preserve the source and ask for clarification; do not swap or invent dates without confirmation.
   - For Actions and Sequences, the audit blocks empty translations and missing source-aligned paths, CVEs, reference URLs, named parameters and camel-case identifiers. Compare any finding with the source before correcting it; never change technical evidence just to silence a warning. The automated patterns are targeted checks, not a substitute for complete semantic review.
   - Mandatory geographic review: follow the router’s `Mandatory Full-Workbook Geographic Review` gate for every run. Scan all populated text cells across all sheets and both languages, review every distinct prose text for geographic names beyond the fixed dictionary, correct all removable matches, and re-scan the final workbook. Record coverage, corrections, protected-token exceptions, and zero unresolved candidates in `geographic_review`. Sampling alone does not satisfy this gate.
   Check at minimum:
   - every selected chunk has translation
   - no Chinese leftovers in `en_*`
   - CVEs, URLs, endpoint paths, versions, and ISO dates are preserved
   - `Disclosure date: YYYY-MM-DD` format is used
   - reference blocks are exactly multiline with one blank line before the marker and no blank line after the marker: `<body text>\n\n请参考：\nhttps://...` / `<body text>\n\nPlease refer to:\nhttps://...`
   - no `_x000D_`, `<br>`, `<span translate="no">`, or flattened reference block remains
   - `cn_desc` body ends with terminal punctuation before any reference block
   - no ATT&CK replacement bleed in descriptions, such as title-case `Malware`, `Persistence`, `Obfuscation`, `Exfiltration`, `Reconnaissance`, `Lateral movement`, `Privilege Escalation`, `Policy`, or `Phishing Email`
   - `validation note replacement` outputs such as `Isolator` or `a Target Validator` are absent from `en_name` and `en_desc` unless source semantics explicitly require them outside note context
   - historical validation terminology rules are enforced: `攻击手法` / `attack techniques` -> `TTPs`, `工控安全` -> `OT Security`, and `#` in English title names becomes `-`
   - `此验证场景` must be translated as `This validation scenario`; never allow `This authentication Scenario` or `authentication scenario` for validation scene descriptions.
   - C2 title terminology must match the standardized Chinese source: `数据泄漏` -> `Data Exfiltration`; do not translate it as `Penetration`, `Penetration Testing`, or `Infiltration`. Malware names such as `AEROSTAT` must remain English and must not become `Airship`.
   - software names match the dictionary or the user-confirmed fallback table below
   - title fields (`en_name`) contain no standalone articles: `a`, `an`, or `the`
   - `Host Command Line` titles use capitalized base-form action verbs after the dash, not lowercase starts, `-ing`, or third-person `-s`
   - `Malicious File Transfer` titles use Title Case for attack/file-type descriptors such as `Malicious Remote Access Tool`, `Malicious Installer Package`, and `Malicious JavaScript Downloader`; keep action and variant fields lowercase, e.g. `download, variant -3`

11. Export and verify the output.
    Mark the project done, then export by reading project chunks and writing `translated_text` back to the original standardized workbook using each chunk's `format_data.sheet`, `format_data.row`, and source header -> target header mapping (`cn_name` -> `en_name`, `cn_desc` -> `en_desc`, `cn_notes` -> `en_notes`, `cn_subject` -> `en_subject`, `cn_body` -> `en_body`). Do not rely on the platform's generic multi-column bilingual XLSX export for validation workbooks, because it can mis-map multi-sheet/multi-source-column output. Open the output with `openpyxl` and verify expected `en_*` fill counts.

## Software supply-chain action titles

For every validation workbook, apply the [software supply-chain action title check](../standardize-validation-rules/SKILL.md#软件供应链安全动作标题) to the final bilingual Actions titles. Match the source by UUID. Keep `Software Supply Chain Security - Malicious File Transfer, ` as the English prefix, and verify the exact package or skill identifier, artifact type, direction, and source variant. Check related Sequences against the scenario format.

## Missing application name review

- Preserve yellow highlights on both title cells for vulnerability rules whose application/product name is missing. Include their sheet, row and UUID in the review report; do not infer a product from a CVE or silently invent one. Also flag obvious missing application names discovered during proofreading, including existing projects.

## Repair Guidance
- Never collapse repeated periods globally: `../`, `../../`, and technical literals must survive punctuation cleanup. For source-aligned repairs, compare complete endpoint/function names, not just their slash-separated prefixes.
- Preserve second-order vulnerability qualifiers and the method that introduces the vulnerable value (for example, `Admins.add` and second-order SQL injection), as well as the later method that consumes it.
- Explicitly inspect translation artifacts such as `can injection`, `user- Manageable`, `seeyon code execution`, and `JavaScript -based`; repair them narrowly outside URLs. Translate prose placeholder text inside example URLs separately from actual reference URLs, and document that intentional difference.
- If the source title and description name different malware families, retain the source evidence and report the exact row for confirmation; do not silently choose a family.
- Fold repeatable safe fixes back into `tools/validation/check_and_fix.py`; keep rules narrow and deterministic.
- Protect URLs before substitutions and never rewrite inside URLs.
- Prefer exact phrase fixes for Google Translate artifacts and validation replacement bleed.
- Do not broaden validation classifications beyond the source Chinese:
  - `AI应用程序漏洞` remains `AI Application Vulnerability`
  - industrial-control / MES / SCADA rows remain industrial-control wording even when paths look web-like
  - generic `应用程序漏洞` must not become `Web Application Vulnerability` unless Chinese says `Web应用程序漏洞`
- Preserve prior validation glossary decisions: use `TTPs` for `攻击手法` in scenario descriptions, use `OT Security` for `工控安全`, and replace `#` with `-` in exported English title names.
- For `数据聚合` in validation titles, use `Data Aggregation`, not `Data Aggregator`.
- In `Command and Control` titles, translate `签入` as `Check-in`, not `checked in`; keep it consistent with the `validation校对` dictionary and historical validation titles.
- Do not add marketing, attribution, or business-value claims that are not present in the Chinese source. Remove invented trailing claims such as `helping enterprises achieve digital transformation and efficient management`.
- For product background sentences, preserve the Chinese information boundary. If the Chinese only says a product is for an industry, do not add launch parties, vendors, cities, or provinces. Example: `律师 e 通是一款律师行业协同办公云平台产品。` -> `Lawyer e-Pass is a collaborative office cloud platform product for the legal industry.` Do not append `jointly launched by China Telecom and Bizhi`.
- Preserve source sentence order in vulnerability descriptions: exploit/vulnerability impact and `Disclosure date: YYYY-MM-DD` should appear before general product background when the Chinese source has that order. Do not move product background ahead of vulnerability cause or impact sentences.
- Distinguish product variants in dictionary and repair rules. `孚盟云 CRM` / `孚盟云CRM` is `Fumasoft CRM`, not `Fumasoft OA CRM`; `孚盟云 OA` is `Fumasoft OA`.
- In `cn_notes`, use `Isolator` for `受保护的沙盘` and `This rule requires Isolator to execute correctly.`
- For `cn_notes` OS/user-profile templates that mention `验证机器人`, keep the Validator concept attached to the endpoint/validator, not as a stray singular suffix after an OS name. Prefer forms such as `on Windows 10, Windows 11, Windows Server 2016, Windows Server 2019, and Windows Server 2022 Validators`.
- In `cn_notes`, follow the historical lowercase role-name style for execution recommendations: `administrator`, `user`, `regular user`, `root user`, `SYSTEM user`, and `non-administrator`. Do not apply title/name capitalization rules to these note roles.
- In `cn_name`, use `Protected Sandbox`, not `Isolator`.
- In `Pipelines.en_name`, preserve leading category `威胁组织 -` as `Threat Group -`. Never move this prefix into the middle of an English sentence. For `威胁组织 - <name> 勒索团伙针对企业的攻击活动模拟`, use `Threat Group - <name> Ransomware Gang, Attack Campaign Simulation Against Enterprises`; include `and Critical Infrastructure` only when the source includes `与关键基础设施`. Title-only corrections must leave both Chinese and English descriptions unchanged.
- In `cn_name` / exported `en_name`, remove standalone title articles (`a`, `an`, `the`) anywhere in the title, including phrases such as `Discover the current user`, `Display a list`, and `using the tasklist command`.
- In `Host Command Line` titles, normalize action phrases to capitalized base form and avoid `-ing`: `Gather`, `Hijack`, `Hook`, `Load`, `Use`, `Write`, `Display`, `Collect`; prefer `via` over `using` in trailing method phrases when it avoids `-ing`.
- In English `Host Command Line` titles, place `(Windows)`, `(Linux)`, or `(macOS)` after the complete action and its trailing `via` / `using` / `with` method, before any final `, variant -n`. For example, use `Connect to RDP via mstsc.exe (Windows)` and `Execute script via AMSI bypass method (Windows), variant -2`. Apply this during project repair as well as final export; preserve command names, paths, parameters, and descriptions.
- In `Malicious File Transfer` titles, normalize attack/file-type descriptors to Title Case while leaving action/variant fields lowercase: `Malicious Remote Access Tool, download, variant -7`; `Malicious Download Script, download, variant -34`; `Malicious Windows Installer Package, download, variant -9`.
- In validation English titles, normalize redundant loader malware nouns: `Loader Malware` -> `Loader`.
- If the standardized Chinese row contains an English ransomware family/group name plus `勒索软件`, preserve that name in English output and do not generalize it. For example, `GLOBAL GROUP 勒索软件` should be `GLOBAL GROUP ransomware`, not `Global ransomware` or `global ransomware`.
- Translate `勒索组织` and `勒索团伙` as `Ransomware Gang` in action and scenario titles. Preserve the actual group name and do not omit `Gang`; for example, `Payload 勒索组织` is `Payload Ransomware Gang`.
- In vulnerability titles, keep vulnerability attributes attached to the vulnerability type. For example, translate `本地权限提升漏洞` as `Local Privilege Escalation Vulnerability`, not `Local, ..., Privilege Escalation Vulnerability`.
- In vulnerability titles, translate `信息泄露漏洞` / `敏感信息泄露漏洞` as `Sensitive Data Exposure`; do not silently rewrite them to `Information Disclosure`.
- In `Protected Sandbox` titles, translate bare `执行` as the noun `Execution`, not the verb `Execute`; keep `Execute` only for host-command-style imperative action titles.
- In `Command and Control` titles, translate `数据泄漏` as `Data Exfiltration`. If an exported title says `Penetration`, `Penetration Testing`, or `Infiltration` while the Chinese title says `数据泄漏`, repair it to `Data Exfiltration`.
- In `Command and Control` titles, render `C&C 心跳通信流量` as `C2 Heartbeat Traffic`, `心跳通信` as `Heartbeat Traffic`, and `命令执行通信流量` as `Command Execution Traffic`; do not duplicate `Communication Traffic`. Restrict the rule to titles and preserve any C2 qualifier and technical identifiers.

## Software Name Fallbacks
Use the `software翻译` dictionary first. If a validation workbook contains a software/product name with no exact dictionary hit, check the row's `notes`/reference URL and apply user-confirmed fallbacks when applicable:

| Chinese/source name | Use |
|---|---|
| `郎速ERP` / `朗速ERP` | `LSERP` |
| `蓝凌EIS智慧协同平台` / `蓝凌 EIS` | `Landray EIS` |
| `ckan` | `ckan` |
| `鼎游票务系统` | `Ectrip Ticketing System` unless user explicitly chooses `Ectrip Cloud Ticketing System` |
| `深信服运维安全管理系统` / `深信服 运维安全管理系统` | `Sangfor OSM` |
| `short-video-maker` | `short-video-maker` |
| `NocoBase` | `NocoBase` |
| `泛微 E-cology10` | `Weaver e-cology10` |
| `WordPress Geo Mashup` | `WordPress Geo Mashup` |
| `Ech0` | `Ech0` |
| `孚盟云 CRM` / `孚盟云CRM` | `Fumasoft CRM` |
| `孚盟云 OA` | `Fumasoft OA` |

When updating titles, also update the matching product mention in `cn_desc`. Preserve source semantics and do not invent an English name when the reference page only supports a conservative transliteration or project/repo name.

## Output
Place outputs under `output/validation_runs/` unless the user requests another destination. Use concise names only; never add verbose delivery/final suffixes:

- `<input-stem>_translated.xlsx`
- `<input-stem>_translated_report.json`

The final bilingual workbook must use the established validation delivery schema, in this exact order:

- `Actions`: `uuid`, `cn_name`, `en_name`, `cn_desc`, `en_desc`, `cn_notes`, `en_notes`.
- `Sequences` and `Pipelines`: `uuid`, `cn_name`, `en_name`, `cn_desc`, `en_desc`.
- `Email`: `uuid`, `cn_subject`, `en_subject`, `cn_body`, `en_body`.

Remove raw/source-only fields such as `vid`, `name`, `desc`, `notes`, and `created` from these delivery sheets. Keep them in the original and intermediate workbooks for traceability; never delete them from the source or platform project. Preserve UUIDs, row order, bilingual values, technical evidence, and intentional yellow review markings. After exporting, reopen the exact delivered workbook and verify the headers and order on each applicable sheet, with no extra populated columns. Do not silently discard unknown sheets or unusual fields that the user explicitly requested; flag a schema conflict for review instead.

The report should include project id, chunk counts, translated counts, header counts, sampled rows, blocking issues, and ATT&CK bleed hits. Do not present the workbook as final unless both the validation script and independent QA pass.

## Additional source-aligned verification
- Preserve product name `The Grid` even though the generic title article check flags `The`; genuine product names are protected evidence.
- `Download` in the file-type phrase `Malicious Download Script` is intentionally Title Case; the separate action field remains lowercase `download`. Record the generic checker warning as a false positive when this is the only match.
- Check Chaskiq against the source; Google may mistranslate it as `Receiver`. Verify `SSRF Vulnerability` does not become `SSRF update`.
- Verify Vite `/@fs/etc/passwd` keeps `@`, and ensure inline C2 URLs followed by Chinese punctuation do not swallow untranslated sentence tails.
- English field repairs must check both the source header and semantic context, especially when the same worksheet row contains title, description and notes chunks. Export again from the corrected owning platform and check all notes against their original note sources.
