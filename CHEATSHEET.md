# OpenCode quick reference

## Custom subagents (installed globally in `~/.config/opencode/agents/`)

All agent commands share the `ag_` prefix, so typing `/ag` lists them together.

| Slash command | Subagent | Use for | Can edit files |
| --- | --- | --- | --- |
| `/ag_review [target]` | `code-reviewer` | Review changes/code for bugs, security, performance, missing tests | No |
| `/ag_test [target]` | `test-automator` | Add or improve automated tests and CI test setup | Yes |
| `/ag_debug [bug]` | `debugger` | Reproduce, root-cause, and fix a bug or failing test | Yes |
| `/ag_optimize [target]` | `performance-engineer` | Profile, benchmark, and optimize hot paths | Yes |
| `/ag_architect [target]` | `architect-reviewer` | Review architecture, design decisions, scalability, tech debt | No |
| `/ag_team [--model flash\|provider/model] [task]` | several in parallel | Run 2+ specialists together; Office Manager returns one consolidated conclusion | varies |

Commands with a `mode: subagent` agent run in a background child session and report back to the parent.
They are just prompts - you can also ask in plain language, e.g. "Use the debugger subagent on this failing test".
`/ag_team` is registered by the Office Manager plugin (not a `commands/*.md` file), so it can read `--model`.

## Office Manager (automatic report analyst)

When one parent session starts **2 or more** watched subagents (`code-reviewer`, `test-automator`, `performance-engineer`, `debugger`, `architect-reviewer`) in parallel, the `office-manager` plugin takes over:

1. As each subagent finishes, its report is sent to a hidden `office-manager` analyst session running in the background. The analyst keeps a running analysis (findings, severity, agreement/conflict, open questions).
2. Once no known subagent in the batch is still running or queued, the analyst writes one consolidated **final conclusion** and posts it back into your session as `[Office Manager - final conclusion]`.
3. If the analyst fails twice to produce a properly formatted `FINAL CONCLUSION`, the plugin posts the raw reports instead as `[Office Manager - analysis unavailable]`.
4. If a subagent finishes after its batch has already closed (for example, the batch skipped because only one subagent started, or the analyst failed), the plugin posts its report separately as `[Office Manager - late subagent report]` instead of dropping it.

Single-subagent runs are left untouched by default (`minChildren: 2`). The analyst session is created with no tools and inherits the parent's model and location unless `--model` is used.

### Choosing a model per run

The global default model in `opencode.json` stays `gateway/qwen3.8-27b` (Dataman LLM). To use another model for one Office Manager batch, pass `--model` to `/ag_team`:

```text
/ag_team --model flash review the login module       # alias -> opencode/deepseek-v4.1-flash-free
/ag_team --model dataman review the login module     # alias -> gateway/qwen3.8-27b
/ag_team -m deepseek review the login module         # unique model id prefix works too
/ag_team -m deepseek#max review the login module     # optional #variant
/ag_team review the login module                     # inherits the session model (default: gateway/qwen3.8-27b)
/ag_team --model default review the login module     # explicitly reset to the session model
/ag_team review login -- --model flash               # -- ends flag parsing; literal --model stays in the task
```

- Short aliases are configured in `opencode.json` under the `office-manager` plugin option `modelAliases`. Defaults: `flash` = `opencode/deepseek-v4.1-flash-free`, `dataman` = `gateway/qwen3.8-27b`, `think` = `gateway/qwen3.8-27b-think`. Add your own aliases there (`null` removes one). Typing `/` then `/ag` shows the current aliases in the `/ag_team` description.
- Without an alias, `--model` accepts `provider/model`, a unique model id prefix/name (e.g. `deepseek`, `muse`), and an optional `#variant`. Ambiguous input lists matching models; unknown models are rejected before anything starts.
- The chosen model is bound to that batch's analyst and to the specialist subagents in that batch; the main agent itself stays on the current session model.
- The flag is stripped before the task text reaches the main agent. Every new `/ag_team` starts a fresh batch with its own model choice; a no-flag command clears any earlier unclaimed `--model` choice for that session. A `--model` value that never produced a manager (for example a skipped single-subagent batch) does not bleed into later batches.
- Use `--` to end flag parsing when the task text itself contains a literal `--model` token.

### Batch and recovery guarantees

- One live batch is "open" per parent at a time. If a new `/ag_team` command arrives while a previous batch still has unreported children, the older batch is sealed and finished with its own children, model, and analyst; the new command starts a separate batch, so reports and finals are not mixed.
- Final conclusions are versioned. If a report arrives after a final was already written (a late sibling that appeared while the analyst was thinking), the analyst is asked for an **updated** conclusion that explicitly supersedes the earlier one.
- Conclusions are persisted before they are delivered. If the plugin reloads or the server restarts after the analyst replied but before delivery, recovery checks the parent's messages and either skips the duplicate or delivers the stored conclusion exactly once; it does not re-ask the analyst for a conclusion it already has.
- A clean plugin unload or reload mid-batch does not post a false `[Office Manager - analysis unavailable]` message. The next runtime resumes the batch from durable state.
- Active batches and pending `/ag_team --model` choices are saved durably as reports come in. After a plugin reload or server restart, the next runtime resumes each batch: it reuses the existing analyst session, picks up children that finished while it was down (from their session outcome), re-asks only reports whose reply was lost, and delivers stored but undelivered conclusions.
- The fallback raw-report bundle is truncated at 160k characters if the combined reports are extremely large.

Tune it in `~/.config/opencode/opencode.json` under the `office-manager` plugin options:
- `minChildren` (default `2`) - set to `1` to summarize even single-subagent runs.
- `watchedAgents` - agent names to watch, or `"*"` for all.
- `settleMs` (default `1500`) - grace period before treating a report as the last known one; also the extra grace window for a late sibling in a batch below `minChildren`.
- `managerTimeoutMs` (default `900000`) - how long to wait for an analyst reply.
- `maxReportChars` (default `24000`) - per-report truncation limit.
- `modelAliases` - short names for `/ag_team --model` (defaults shown above; set an alias to `null` to remove it).
- `recoveryTtlMs` (default `86400000` = 24h) - how old an unfinished batch may be and still be resumed after a plugin reload or server restart.

Files:
- Plugin: `~/.config/opencode/office-manager/index.js` (`package.json` alongside) - also registers `/ag_team`
- Analyst prompt: `~/.config/opencode/agents/office-manager.md` (hidden, `mode: subagent`)

## Seeing and choosing agents in the TUI

- Type `/` - lists all slash commands; type `/ag` to see only the agent commands (`/ag_review`, `/ag_test`, `/ag_debug`, `/ag_optimize`, `/ag_architect`, `/ag_team`)
- `/agents` or `Ctrl+X` then `A` — agent picker
- `Shift+Tab` — cycle primary agents
- `Ctrl+P` — command palette (every action in the current view)
- `Ctrl+Shift+N` — Unicorn notepad for notes on the side
- `/unicorn` — Unicorn plugin feature switches

## Files

- Subagent definitions: `~/.config/opencode/agents/*.md`
- Slash command definitions: `~/.config/opencode/commands/*.md`
- Global server config: `~/.config/opencode/opencode.json`
- Global TUI config: `~/.config/opencode/cli.json`
- Office Manager plugin: `~/.config/opencode/office-manager/` (registered in `opencode.json` under `plugins`)

## Editing or adding one

- New command: add `~/.config/opencode/commands/name.md` with `description`, `agent`, and a prompt body.
- New subagent: add `~/.config/opencode/agents/name.md` with `description`, `mode: subagent`, optional `permissions`.
- Both reload live; use `/reload` if something does not show up.
