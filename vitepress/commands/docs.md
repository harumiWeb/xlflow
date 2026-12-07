# xlflow docs

## When to use this command

Use the [task guides](../guides/#development-tasks) to choose a workflow for
the installed xlflow release. Use each command's `--help` for precise syntax.

## Prerequisites

The xlflow executable contains the guides. No project, Excel, network
connection, or installed Agent Skill is required.

## What this command reads and changes

`docs list` prints the catalog in workflow order. `docs show <topic>` prints
the requested guide as Markdown. Neither command changes project state.

## Effect on source-of-truth state

The guides explain which state a workbook operation reads or changes.
Displaying a guide has no effect on source files, saved workbooks, or sessions.

## Common workflows

```sh
xlflow docs list
xlflow docs show sync-workbook
xlflow docs list --json
xlflow docs show release-artifacts --json
```

In the standard JSON envelope, `docs list` returns `docs.topics`, an array
of objects with `topic` and `description`. `docs show` returns those fields
plus `markdown` directly under `docs`.

## Common failures

Unknown topics return exit code 2 and `error.code = "docs_topic_unknown"`
in JSON mode. Run `xlflow docs list` for available topic names.
