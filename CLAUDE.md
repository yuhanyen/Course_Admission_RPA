# CLAUDE.md

This file gives AI assistants the context needed to work effectively in this repository.

## Project Overview

**Course Admission RPA (課程報名與職能推薦分析系統)** is a Gradio-based interactive
web app that automates admission processing for government / corporate training
courses. Given a registration list and a competency matrix, it scores applicants,
recommends competencies via an external API, generates ranked admitted (正取) and
waitlist (候補) rosters, and exports them to Excel.

The codebase is a small set of **standalone single-file Gradio applications** —
there is no package structure, no shared modules, and no test suite. Each
`app*.py` file is a complete, independently runnable program.

The primary working language of the UI, data columns, and comments is
**Traditional Chinese**. Preserve Chinese strings exactly — column names like
`"性別"`, `"電子信箱"`, `"報名順序"` are used as DataFrame keys and must match the
input file headers character-for-character.

## Repository Layout

```
Course_Admission_RPA/
├── app.py                       # PRIMARY app — current production entry point
├── app_輸入來源查調系統.py        # Variant: ingests a different "source query" CSV export format
├── app0331.py                   # LEGACY (v2.1) — older Colab-generated multi-tab app, different feature set
├── requirements.txt             # gradio, openpyxl, requests, xlsxwriter
└── README.md                    # User-facing docs (Chinese), feature walkthrough, API spec
```

There is no `data/` directory committed; sample/exported files are handled at
runtime via temp files.

### Which file is which

- **`app.py`** — the canonical app. A 5-step linear workflow (import → recommend
  → score → select → export). **Default target for new work** unless the user
  says otherwise.
- **`app_輸入來源查調系統.py`** — same engine as `app.py`, but
  `load_enrolled_students_from_csv` is adapted to a different government export
  format: it filters out `狀態 == "未填報-未填寫"` rows and renames source columns
  (e.g. `公務電話(含區碼與分機)` → `連絡電話`, `公務信箱` → `電子信箱`). If you change
  scoring/selection logic in `app.py`, check whether the same change belongs here.
- **`app0331.py`** — a **legacy** Colab-exported version (`數發部課程錄訓RPA v2.1`).
  Different architecture: tabbed UI (設定參數 / 錄訓黑名單 / 錄訓計算 / 名單查詢),
  slider-driven scoring parameters, Excel-merge of two files, and ROC-calendar
  date parsing. Treat as reference/history; do not assume its functions exist in
  the other files.

## Running the App

```bash
pip install -r requirements.txt
python app.py            # or: python app_輸入來源查調系統.py
```

The server binds to `0.0.0.0` on `$PORT` (default **7860**):

```python
port = int(os.environ.get("PORT", 7860))
demo.launch(server_name="0.0.0.0", server_port=port)
```

This makes the apps deployable to Render / Replit / Hugging Face Spaces with no
code changes — just set the `PORT` env var. There is no build step, linter, or
test runner configured.

## Architecture of `app.py`

A single Gradio `Blocks` UI built in `setup_gradio_interface()`, wired to plain
Python functions. Data flows between steps through `gr.State` objects rather than
a database:

- `enrolled_students_state` — list of dicts parsed from the registration CSV
- `scored_result_state` — the scored/ranked DataFrame
- `course_name_state` — course name auto-extracted from the CSV

### The 5-step pipeline (and the functions behind each)

1. **Import** — `load_enrolled_students_from_csv` → calls `fix_broken_csv_lines`
   (repairs rows split by stray newlines, normalizes phone columns via
   `normalize_phone`), assigns `報名順序` (registration order, numbered in
   reverse so earliest = highest), and produces a summary log.
2. **Recommend** — `call_api_and_fill_skills` → POSTs to the external
   competency API and fills three skill textboxes (user-editable).
3. **Score** — `analyze_competency` → `compute_scores_and_explanations` reads
   the Excel competency matrix and computes each applicant's `推薦總分`.
4. **Select** — `precheck_constraints` → `check_constraints_before_selection`
   validates quotas before enabling the select button;
   `handle_final_selection` → `generate_final_list` builds 正取/候補 lists.
5. **Export** — `export_excel_file` writes a two-sheet `.xlsx`
   (`正取名單`, `候補名單`) to a temp file.

### Scoring rules (business logic — change carefully)

Defined as module-level constants at the top of `app.py` and used in
`compute_scores_and_explanations`:

- **Missing competency**: `+4` points per competency the applicant lacks
  (`score1 = len(lacking_skills) * 4`).
- **Remote area** (`remote_area_keywords` = 台東/臺東/花蓮; phone prefixes
  `038`, `089`): `+3`.
- **Island area** (`island_area_keywords` = 澎湖/蘭嶼/金門/馬祖/小琉球/綠島;
  prefixes `082`, `0826`, `0836`): `+5`.
- **Blacklist** (`blacklist_names`, ~47 hardcoded names): `-3`. Note: the list
  holds **names**, but the deduction is currently keyed on `email in blacklist`
  in the scoring function — be aware of this name/email mismatch before
  "fixing" it; confirm intent with the user.

**Ranking order** (used in both scoring and final selection):
`推薦總分` descending → `職能總分` ascending → `報名順序` ascending. Higher
recommendation score wins; ties broken by lower existing competency, then
earlier registration.

`generate_final_list` first fills gender quotas (`f_count` females, `m_count`
males by rank), then tops up to `total_num` from the remaining pool, dedupes,
re-ranks, and labels `正取 N` / `候補 N`.

### External dependency

Competency recommendation calls a hardcoded external service:

```
POST https://rd-ai-knowledge-navigator.onrender.com/process
Body: { "title", "content", "hour" }
Resp: { "top_competencies": [...] }
```

A 50s timeout is set. Network failure is caught and surfaced in the UI log
rather than raised — keep this non-fatal behavior when editing the API call.

## Input / Output Contracts

**Registration list (CSV)** — expected columns include: 姓名, 電子信箱, 性別,
機關名稱, 連絡電話, 聯絡手機, 課程名稱. The parser tolerates broken/wrapped lines
and `utf-8-sig` BOM. The `app_輸入來源查調系統.py` variant expects the raw
government export schema and renames columns itself.

**Competency matrix (Excel `.xlsx`)** — columns: 姓名, 電子信箱, plus one column
per competency indicator holding `0`/`1`. Applicants are matched to rows by
`(姓名, 電子信箱)`.

**Output (Excel `.xlsx`)** — two sheets, `正取名單` and `候補名單`. Filename is
sanitized from the course name and prefixed onto a temp file.

## Conventions & Gotchas

- **Chinese identifiers are load-bearing.** DataFrame column names, UI labels,
  and dict keys are Chinese literals that must align with input files and with
  each other across functions. A typo silently produces empty/zero scores.
- **Single-file apps, no imports between them.** Don't refactor shared logic
  into a module unless the user asks — these files are meant to be copy-deployed
  independently. When fixing a bug in `app.py`, consider porting it to
  `app_輸入來源查調系統.py` (which shares most of the engine).
- **Errors are surfaced in the UI, not raised.** Most handlers return
  `(value, log_message)` tuples and catch exceptions into a `❌ …` log string.
  Follow this pattern so the Gradio UI stays responsive.
- **No tests / no CI.** Validate changes by running the app and exercising the
  relevant step manually with representative CSV/Excel inputs.
- **`app0331.py` is a different generation.** Its functions, parameters, and UI
  do not match the other two files; don't cross-reference it as if it were
  shared code.

## Git Workflow

- Active development branch for this work: `claude/claude-md-docs-1q7mpz`.
- Default branch: `main`.
- Commit history shows the apps evolved largely through GitHub web edits and
  file renames. Keep commit messages clear and descriptive.
- Push with `git push -u origin <branch-name>`. Do **not** open a pull request
  unless explicitly asked.
