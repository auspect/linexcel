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

In 20 sessions of one agent on generated workbooks of 192 to 60,000 formulas,
the skill more than halved the cost of an answer and the number of tool calls.
Right answers were as frequent without it, to within one session. On small
workbooks it changes neither, and takes longer. The agent could not drive Excel,
and the two other sessions where Excel or LibreOffice calculated for it are
reported apart. The
[tasks, the results and their limits](https://github.com/auspect/linexcel/blob/main/evals/linexcel/README.md)
are in the repository.

The first question about a workbook builds an index, which takes about a minute
for 100,000 formulas. The next ones read it.

## Data

The skill contains no code. The agent runs linexcel on your machine, and
linexcel sends nothing anywhere; your agent sends the replies it reads to its
own model provider. See [Data handling](data-handling.md).
