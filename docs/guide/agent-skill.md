# Install the skill for coding agents

The linexcel skill tells a coding agent which command answers a question about
an Excel workbook, and how to read the reply. It is one `SKILL.md` file in the
[Agent Skills](https://agentskills.io/specification) format, which most coding
agents read. An agent loads it when a question is about the formulas of a
workbook, and leaves it alone when the task is to create one or to read a CSV
file.

The skill runs the `linexcel` command. Install it where the agent runs:

```sh
python -m pip install linexcel
linexcel inspect --help
```

If the second command is unknown, the installed version is older than the
skill: upgrade linexcel. Both need a release later than 1.22.1.

## Install

With the [GitHub CLI](https://cli.github.com/manual/gh_skill_install), from the
latest release:

```sh
gh skill install auspect/linexcel linexcel
```

With the [skills](https://github.com/vercel-labs/skills) installer, from the
main branch:

```sh
npx skills add auspect/linexcel --skill linexcel
```

Both ask for the agent and for the scope: this project, or every project. They
copy the skill and nothing else of this repository.

Without an installer, copy
[`skills/linexcel/SKILL.md`](https://github.com/auspect/linexcel/blob/main/skills/linexcel/SKILL.md)
to `.agents/skills/linexcel/SKILL.md` in the project, or to the folder where
your agent looks for skills.

To update it later, run `gh skill update linexcel` or `npx skills update linexcel`.

## Skill or MCP server

For the nine [questions about a workbook](cli.md#ask-one-question-at-a-time),
from `inspect` to `diff`, both give the same answers. The [MCP server](mcp.md)
suits a client that has no shell, or that asks for approval at each command. The
skill needs no configuration, and the agent can combine commands with its other
tools. With both installed, the skill tells the agent to call the MCP tools.

Reading VBA is a command only: the MCP server has no tool for `linexcel macros`.
That command prints the whole source as JSON, with no pages, no size limit and no
command to retry, and it takes no `--refs-dir`.

## What it changes

One agent, with one model, answered five questions on generated workbooks of 192
to 60,000 formulas: 11 sessions with the skill and 9 without it. With the skill,
an answer cost 59% less and took 4.7 tool calls on average, against 10.0.

- Without the skill, the question that asks to recalculate one result rests on a
  single session, which ran out of time. On the four other questions, the cost is
  53% lower and the tool calls 41% fewer.
- Two more sessions without the skill are not counted, because the Excel or the
  LibreOffice of the machine calculated the answer. With them, the cost is 54%
  lower and the tool calls 46% fewer.
- Right answers were as frequent without the skill, to within one session.
- On small workbooks the skill changes neither the cost nor the tool calls, and
  takes longer.

The
[tasks, the results and their limits](https://github.com/auspect/linexcel/blob/main/evals/linexcel/README.md)
are in the repository.

The first question about a workbook builds an index, which takes about a minute
for 100,000 formulas. The next ones read it.

## Data

The skill contains no code. The agent runs linexcel on your machine, and
linexcel sends nothing anywhere; your agent sends the replies it reads to its
own model provider. See [Data handling](data-handling.md).
