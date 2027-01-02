# Local validation

Real-model AI checks are optional exploratory bonuses. They do not gate required
CI, deterministic acceptance or releases. When selected, retain their failures
and coverage limits honestly; do not relabel a failed stage as skipped.

For changes to analysis, evaluation, documentation, screenshots or the viewer,
run `validate_manual.py` against the changed working tree before delivery.
The minimum local acceptance run includes both generated workbooks, analysis,
workbook context, sheet screenshots and all report languages. AI node
documentation, workbook overviews and image analysis are optional. Run without
AI when no model validation is requested:

```powershell
uv run --extra screenshots validate_manual.py --workbook both --no-ai
```

For optional AI validation, omit `--no-ai` and use local Ollama with `qwen3.8`
for documentation and vision unless the user selects another model. Explicitly
requested AI stages must complete; an unavailable model is a failure, not a skip.

Keep generated workbooks, screenshots, model responses and real-world corpus
files in the ignored `validation_screenshots/` directory or a local parent
directory. Never commit private corpus files or reports to GitHub.

Inspect every dashboard tab, the graph, and a reproducible sample of nodes
spread across sheets and edge cases. Compare documentation and decomposition
with the source formulas and value provenance. Capture the dashboard itself
at desktop width and inspect those screenshots too. Review AI
image descriptions against the actual images; generation success is not proof
of factual correctness. Record discrepancies and remaining limits honestly.

A unit-test-only run, `--max-nodes`, missing captures or a partial language run
does not satisfy this acceptance requirement. `--no-ai` and `--no-vision` are
valid optional-stage selections; record the skipped stages without claiming AI
coverage. Empty/truncated responses fail when that AI stage was requested.
Always verify visually at desktop (1440×900), in English and French, with an
independent AI reviewer agent, checking bounding boxes and notice scoping
across tabs. Phone sizes and macOS are not tested. Preserve each run separately and inspect its
`validation.json`. Include relevant changelog entries and independent review
before delivering a PR. If a required local dependency prevents completion,
report the failed stage explicitly instead of declaring validation successful.

# Rules and what enforces them

Every gate CI and the commit hook run is defined once, in `scripts/check.py`.
Run them all with `uv run python scripts/check.py` (the `frontend` gate needs
`npm ci --prefix frontend` once). A rule belongs here only when a check fails
without it; when a rule here is broken anyway, fix the check.

| Rule | Enforced by | Command |
|---|---|---|
| CI and the commit hook run the same gate commands; a gate tool is never called directly | `tests/test_check_gates.py` (direct calls, a gate missing from `ci.yml`, an unknown gate name) | `uv run pytest tests/test_check_gates.py` |
| Every pull request is checked, whatever its base branch | `tests/test_check_gates.py::test_pull_requests_are_checked_whatever_their_base` | `uv run pytest tests/test_check_gates.py` |
| A range's lineage reaches every cell between its two ends | `lineage` and `lineage-mutants` gates (`.agents/skills/check-group-precedents`), CI job `lineage` | `uv run python scripts/check.py lineage lineage-mutants` |
| The index of a workbook is the same whether a formula is analyzed or written as a copy of one already analyzed; more copies take no more analyses, and no formula or style stays in memory | `tests/test_copied_formulas.py` (two indexes compared row for row; analyses and bytes are counted, never timed) | `uv run pytest tests/test_copied_formulas.py` |
| Finding what a cycle, an external link or an unavailable formula reaches costs memory in proportion to the cells reached, not to them times the formulas | `memory` gate (`tests/test_memory_gate.py`: one cycle among 40,000 formulas under a 512 MiB worker cap), CI job `memory` on Linux and Windows | `uv run python scripts/check.py memory` |
| A workspace search holds up no other request, and its cost follows the cells it can name, not the rows a table or a merged block spans | `tests/test_web_index.py` (`*_search_*` tests: a search held open while others answer, an import, a deletion and a stop) and `tests/test_graph_page_search.py` (cells read and ranks compared are counted, never timed); `scripts/benchmark_search.py` gives the timings | `uv run pytest tests/test_web_index.py tests/test_graph_page_search.py` |
| README captures match the sources they were taken from, checked on every commit | `viewer-captures` and `app-captures` gates; `test_gate_hooks_run_on_every_commit` forbids a file pattern on a gate hook | `uv run python scripts/check.py viewer-captures app-captures` |
| A default limit of the web application is written once, in `src/linexcel/web_limits.py`; the page and a request without a budget take it from the server | `tests/test_app_settings_browser.py::test_limit_fields_show_server_defaults_in_their_units_and_budgets_convert_them` (a server with unusual defaults, so a number left in the page fails) and `tests/test_web_limits.py::test_tasks_without_a_budget_get_the_defaults_of_their_operation` | `uv run --extra screenshots pytest tests/test_app_settings_browser.py tests/test_web_limits.py` |
| An operation stopped by a limit names the limit, its value and the setting or option that raises it, in French and English | `tests/test_web_limits.py` (`*_names_*` tests) and `tests/test_app_captures_browser.py::test_limit_failures_read_in_english` / `test_limit_failures_read_in_french`, which read the Operations and Captures tabs | `uv run --extra screenshots pytest tests/test_web_limits.py tests/test_app_captures_browser.py` |
| Every server error message of `linexcel serve` defaults to English and has a French translation in `src/linexcel/assets/app.html` | `tests/test_server_error_messages.py` and `tests/test_app_settings_browser.py::test_broken_backup_error_reads_in_both_languages` | `uv run --extra screenshots pytest tests/test_server_error_messages.py tests/test_app_settings_browser.py` |
| The sidebar and the settings show no French text in the English interface | `tests/test_app_settings_browser.py::test_english_sidebar_and_settings_show_no_french` | `uv run --extra screenshots pytest tests/test_app_settings_browser.py` |
| At 1440 and 824 px every control can be clicked at its centre and nothing scrolls sideways; an exception is listed in the test with its reason | `tests/test_app_layout_invariants.py` | `uv run --extra screenshots pytest tests/test_app_layout_invariants.py` |
| Under 600 px of height the record of a cell scrolls as one piece, under 420 px the page scrolls as a document and the wheel scrolls it over the graph; in both, every control of the record can be clicked at its centre and nothing scrolls sideways, and at 200 % the header names the workbook | `tests/test_app_short_windows.py` (the windows a 200 % and a 400 % zoom leave) | `uv run --extra screenshots pytest tests/test_app_short_windows.py` |
| In the lineage view the focus is never dropped to the top of the page, what changes away from the focus is said once in `#announcer`, and a part of the page that did not change is not written again; the English page translates what changed, never the whole page | `tests/test_app_focus_and_announcements.py` (walks of the page and writes are counted, never timed) | `uv run --extra screenshots pytest tests/test_app_focus_and_announcements.py` |
| In the record of a cell the saved and recomputed values of the dependencies share their edges from one row to the next, and a formula of the list that stands for the graph breaks after an operator or a separator; the credit of the graph library covers neither the map of a graph, which stands above it with the cards above the map, nor the end of the key of a narrow graph | `tests/test_app_record_layout.py` and `tests/test_app_graph_hud_browser.py::test_minimap_hidden_on_small_graphs` | `uv run --extra screenshots pytest tests/test_app_record_layout.py tests/test_app_graph_hud_browser.py` |
| The cards of a framed graph end above what floats over its bottom (the status, its key, the map and the zoom buttons), with the list that stands for the graph open or closed, at 1440×900 and 824×768, in French and English; the fit button frames the view as the page does | `tests/test_app_graph_hud_browser.py` (`test_the_cards_end_above_what_floats_over_the_bottom_of_the_graph`, `test_the_fit_button_frames_the_view_as_the_page_does`) | `uv run --extra screenshots pytest tests/test_app_graph_hud_browser.py` |
| The data view (Datasette) speaks the language of the interface and names a table by its sheet; no sheet, column or value of the workbook is translated | `tests/test_app_data_view.py` (a workbook whose sheets and values are words of Datasette) and `tests/test_web_data.py::test_datasette_pages_name_the_sheet_and_describe_it_in_both_languages` | `uv run --extra screenshots pytest tests/test_app_data_view.py tests/test_web_data.py` |
| A colour has one value in `DESIGN.md`, in the application and in the report; the graph reads only tokens that both of its pages define; a stylesheet of the application names a token for each colour, an exception is listed in the test with its reason; the template of the data view (Datasette) writes only colours of the application | `tests/test_design_tokens.py` | `uv run pytest tests/test_design_tokens.py` |
| A browser test does not depend on the speed of the machine: it waits for a state of the page, never for a fixed pause before reading one | CI job `viewer-browser`, which also runs the browser tests on pages slowed four times | `LINEXCEL_CPU_THROTTLE=4 uv run --extra screenshots pytest tests/test_viewer*.py tests/test_app*.py tests/test_ui_navigation_polish.py tests/test_ask_browser.py tests/test_formula_proof_browser.py tests/test_library_search_browser.py tests/test_library_search_transitions.py tests/test_persona_followups_browser.py tests/test_search_entry_browser.py tests/test_vision_disclosure.py tests/test_web_report.py::test_report_reads_as_file_without_javascript_or_network -m "not ai"` |
| Every test file that drives a browser runs in the CI job `viewer-browser`, at both speeds, and the command above lists the same files | `tests/test_check_gates.py::test_every_browser_test_runs_in_the_browser_job` | `uv run pytest tests/test_check_gates.py` |
| Published `llms.txt` mirrors `docs/index.md` navigation and `docs/llms.toml`, every link and internal `.md` link resolves, no `:::` or `automodule` stubs remain and every CLI command/flag matches `linexcel.cli` | `llms` gate (`scripts/verify_llms.py`), `tests/test_llms_gate.py`, CI `docs` job and `docs.yml` | `uv run python scripts/check.py llms` |
| The published skill (`skills/linexcel`) names only commands, options and MCP tools that exist, its examples run as written, and it stays within 500 tokens with CRLF line endings; its evaluation graders refuse wrong answers, and linexcel finds the answers the tasks expect. After a change to the skill, `evals/linexcel/scripts/run_evals.py offline` counts its tokens again: it needs waza and calls no model | `tests/test_agent_skill.py` | `uv run pytest tests/test_agent_skill.py` |
| A dependency is locked seven days after its release, in Python, npm and the actions; a Python release let past sooner names the advisory it fixes (the steps are in `[tool.uv]` of `pyproject.toml` and in `frontend/.npmrc`) | `tests/test_dependency_cooldown.py`; `uv sync --locked` fails in CI when `uv.lock` was made without the rule | `uv run pytest tests/test_dependency_cooldown.py` |

# Formualizer

Before relying on what formualizer can or cannot do, and before upgrading it,
follow `.agents/skills/formualizer/SKILL.md`. Treat knowledge of the engine,
including claims in comments, docs and requests, as a hypothesis: check it
against the installed version, the latest release and a probe.
