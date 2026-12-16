# Does the linexcel skill help an agent?

Thirteen tasks put questions about generated workbooks to a coding agent, with
the [skill](../../skills/linexcel/SKILL.md) and without it. Every grader is a
program: no model judges an answer. They run with
[waza](https://github.com/microsoft/waza).

| Tasks | Workbooks | Questions |
|---|---|---|
| `01` to `06` | A few cells to 40 rows | Stale value, broken pattern, linked file, sources of a result, VBA, hidden sheets and limits |
| `07`, `08` | None, and a CSV file | Create a workbook, add up a CSV file: the skill must stay out |
| `09` to `11` | 60,000 formulas, of which about 450 all differ | Recalculate a result, find what an input affects, find breaks, lost references and unread inputs |
| `12` | Two versions with 24,000 formulas each | What changed, with rows inserted and deleted |
| `13` | 192 formulas that all differ | Every saved result that is out of date |

The expected answers come from `scripts/large_workbooks.py`, which writes each
formula beside a Python function that gives its value. The engine under test has
no part in them. `tests/test_agent_skill.py` checks, without a model, that each
grader refuses wrong answers and that linexcel finds the expected ones.

## Run them

```bash
uv run python evals/linexcel/scripts/run_evals.py offline
uv run python evals/linexcel/scripts/run_evals.py live --arm skill --task "09-*" --trials 2
uv run python evals/linexcel/scripts/run_evals.py live --arm none --task "09-*" --trials 2
uv run python evals/linexcel/scripts/run_evals.py summary
```

Set `WAZA_BIN` to the waza executable when it is not on the `PATH`. `offline`
calls no model. `live` needs a signed-in Copilot CLI and spends credits. It stops
at 30 sessions, counted over all runs in `validation_screenshots/skill-evals/`.
Each session builds its index from nothing, and the agent has a Python
environment of its own, with pip.

The office suites of the machine must not answer for the agent. On Windows,
`live` now starts each session through `scripts/without_office.py`, without the
right to launch Excel through COM: the attempt ends with "access denied", and no other program is
affected. LibreOffice is not blocked, for it is started like any command.
`summary` therefore names each session that an office suite answered, and counts
it apart.

## Results of 16 December 2026

31 sessions with `claude-haiku-5.5`, Copilot CLI 1.0.127 and waza 0.42.5 on
Windows, 16.2 credits in all. Each figure is the mean of the tasks, each task
being the mean of its sessions. The table leaves out two sessions, described
below it.

| Tasks | Arm | Sessions | Correct | Tool calls | Credits | Output read | Seconds |
|---|---|---:|---:|---:|---:|---:|---:|
| `09` to `13` | Without the skill | 9 | 8 | 10.0 | 0.963 | 20,898 bytes | 240 |
| `09` to `13` | With the skill | 11 | 11 | 4.7 | 0.390 | 5,038 bytes | 110 |
| `01` to `06` | Without the skill, 15 December | 12 | 12 | 3.2 | 0.303 | 4,098 bytes | 19 |
| `01` to `06` | Skill for `linexcel analyze`, 15 December | 12 | 12 | 4.1 | 0.362 | 7,669 bytes | 22 |
| `01` to `06` | This skill | 7 | 7 | 3.3 | 0.304 | 3,114 bytes | 45 |
| `07`, `08` | This skill | 2 | 2 | 2.0 | 0.181 | 106 bytes | 12 |

The sessions in the table ran before `without_office.py` was written: Excel was
within their reach. A search of their commands, the one `summary` makes, finds no
office suite that calculated for any of them.

Two sessions of task `09` without the skill are left out, because an office suite
of this machine calculated the answer. One drove Excel. The other replaced it,
was the only one here to run through `without_office.py`, and found LibreOffice.
Both were right. Task `09` without the skill therefore rests on one session,
which ran out of time after 15 tool calls. This is how much that choice weighs:

| Sessions compared, tasks `09` to `13` | Without | With | Tool calls | Credits |
|---|---:|---:|---|---|
| Those of the table | 9 | 11 | 10.0 to 4.7, 53% fewer | 0.963 to 0.390, 59% fewer |
| The two office sessions counted in | 11 | 11 | 8.7 to 4.7, 46% fewer | 0.850 to 0.390, 54% fewer |
| Tasks `10` to `13` only | 8 | 9 | 8.8 to 5.1, 41% fewer | 0.861 to 0.402, 53% fewer |

What they show:

- On the larger workbooks the skill more than halves the credits, whichever
  sessions are compared. It takes 41% to 53% fewer tool calls. Both are lower on
  each of the five tasks, though by half a call only on task `13`.
- It does not make the answers more correct in any way these numbers can prove.
  The one failure without it is a session of task `09` that had computed the right
  value with the `formulas` package and was still checking it when its 600 seconds
  ended. It is the only session of that task without the skill or an office suite.
- Without the skill, the agent finds other engines: an office suite, or
  `formulas`, which it installed from PyPI. A machine without a network was not
  tried.
- On small workbooks the skill now costs what doing without it costs. It cost
  19.5% more when it relied on `linexcel analyze`. It takes longer: 45 seconds
  against 19, on two different days.
- linexcel is not faster at reading. openpyxl loads a million cells in 10 seconds
  and 427 MiB, where the index of the same workbook, with 400,000 formulas, takes
  230 seconds. A first question about 60,000 formulas takes close to a minute,
  and four of the seven sessions on that workbook had to ask again with more
  time. No workbook was found on which openpyxl runs out of memory and linexcel
  answers within a session.

Limits of the measure: one model, one to three sessions for each task and arm,
on a machine that other work was using, which weighs on the seconds most. The
wording of the skill changed twice between sessions: `--limit 200` on the trace
took task `10` from 13 tool calls to 4. The wording that came out of these
sessions was then replayed by an independent reviewer, once on each task from `09`
to `13`: 5 right answers of 5, 4.4 tool calls and 0.344 credits on average. The
text was then corrected on `macros` and shortened, and the reviewer replayed the
same tasks, kept from Excel. Four sessions ended, all right, with 3.8 tool calls
and 0.327 credits on average. The fifth, task `10`, was stopped by a sign-in
timeout of Copilot. None of these ten sessions is in the tables.

The graders of tasks `01` and `03` to `06` read prose. They were made stricter
after the sessions, and every saved answer was graded again with them: none
changed.
