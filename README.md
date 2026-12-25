# OpenCode Global Config

This repository tracks the OpenCode configuration directory at `~/.config/opencode`.
It is an ongoing project: the Office Manager plugin, custom agents, commands, and docs evolve over time.

## Secrets

Two config files contain secrets and are **excluded from git** via `.gitignore`:

| File                        | Contains          | Template              |
| --------------------------- | ----------------- | --------------------- |
| `opencode.json`             | Gateway API key   | `opencode.json.example` |
| `service.json`              | Service password  | `service.json.example`  |
| `sensitive-encrypt/*-private.pem` | RSA private keys | *(regenerate)*     |

On a fresh clone, copy each `.example` file to its real name and fill in the values.
Private keys must be regenerated locally (the public keys are committed).

## Layout

```
agents/            Subagent definitions (code-reviewer, debugger, …, office-manager)
commands/          Slash command definitions
office-manager/    Office Manager plugin (the main project)
sensitive-encrypt/ Sensitive-file encryption/decryption plugin
CHEATSHEET.md      Quick reference for agents, commands, and plugin options
cli.json           TUI keybinds and appearance (no secrets)
```

## Office Manager plugin

The plugin in `office-manager/` watches parallel batch of specialist subagents and
delivers one consolidated conclusion per batch. Run its test suite:

```powershell
node office-manager/harness/test.mjs
```

The harness (`office-manager/harness/`) simulates the OpenCode V2 plugin context
(sessions, events, storage, model registry, command registration) and drives the
plugin end-to-end: incremental analysis, final delivery, reload recovery, model
scoping, late reports, and failure fallback. 30 tests.

See `CHEATSHEET.md` for full option documentation.

## Known gaps (future evaluation)

These are acknowledged limitations of the harness or the plugin that should be
re-visited as the project evolves. They are **not** known bugs — the current code
is correct for all of them — but they represent unproven or under-tested paths.

### Harness fidelity

| # | Gap | Detail | Why it matters | Suggested action |
|---|-----|--------|----------------|------------------|
| 1 | `event.subscribe` drops the `types` filter | The mock (`test.mjs` `ctx.event.subscribe`) ignores the `types` array that `index.js` passes (`SUBSCRIBED_EVENTS`, 6 event names). A regression where the plugin forgets to include an event type (e.g. `session.deleted`) would not be caught. | A silently un-subscribed event type means missed lifecycle transitions. | Update the mock to respect `types`; add a test asserting an event *not* in `SUBSCRIBED_EVENTS` is not delivered. |
| 2 | `storage.scan()` signature is wrong | The mock takes no arguments and returns a raw `[key, value][]` array. The real V2 API requires `{ prefix }` and returns `{ entries, next? }`. | The plugin doesn't call `scan` today, so nothing breaks. A future `scan`-based cleanup (e.g. expired batch GC) would fail against the real API while passing the harness. | Fix the mock signature; add a stub test that exercises a `scan` call. |
| 3 | `ctx.session.prompt` returns `undefined` | The real API returns `Promise<SessionInboxUser>`. The plugin never uses the return value, so this is not a correctness bug. | If a future change relies on the inbox item (e.g. for delivery tracking), the harness cannot detect it. | Update the mock to return a plausible inbox object; assert the plugin doesn't break. |
| 4 | Cross-location event leakage untested | `onCreate` keys off `data.parentID` and `data.agent` with no location filter. The harness is single-location. | A regression that starts tracking children from other workspaces would pass silently. | Add a test emitting a `session.created` whose `parentID` belongs to a different location; assert the plugin does not track it. |
| 5 | `resetRuntime` usage is inconsistent | Some reload tests call `resetRuntime()`; others hand-roll registry surgery. `pendingManagerModels` is registry-level state not cleared by `stop()`. | No current test leaks, but it's a latent hazard as the suite grows. | Standardise on `resetRuntime()` in every test that simulates a restart; add a comment explaining why. |

### Untested plugin paths

| # | Gap | Detail | Why it matters | Suggested action |
|---|-----|--------|----------------|------------------|
| 6 | Manager timeout fallback is unobservable in the harness | The `setTimeout` in `askManager` is `unref()`'d (intentional: must not keep the Node process alive after unload). In the live server the long-lived event loop keeps the timer armed, so the fallback fires. The harness cannot honestly reproduce this. | If the manager hangs in production, the fallback *should* fire, but it is completely unverified. | Add a comment near `askManager` documenting the `unref` rationale. For runtime evidence, do a live smoke test: set `managerTimeoutMs` low, point at a dead model, confirm the fallback notice appears. |
| 7 | In-flight manager prompt during reload | The harness cannot model the real gap: a reload between `session.prompt` resolving and the first assistant message being written leaves the manager session with a user prompt but no assistant reply. `recoverBatch` has no explicit branch for this case. | On a reload in that narrow window, the stored `askedFinal` flag is true but there is no assistant text to read. The current code falls through to the "pending user prompt" path, which works, but is not explicitly tested. | Add a test: prompt the manager, capture the snapshot *before* the assistant message is written, reload, and assert recovery re-asks or waits correctly. |
| 8 | `recoveryTtlMs` expiry untested | State and late-child TTL expiry on restore (`index.js` ~line 1293, 1318) is never exercised. | A stale batch older than 24 h should be dropped silently. Untested. | Add a test: persist state, manipulate the timestamp to exceed `recoveryTtlMs`, restore, and assert the batch is not recovered. |
| 9 | Succeeded-but-empty child not asserted | Only an *interrupted* empty child is tested. A *succeeded* child with no assistant text (`index.js` ~line 512) is not. | A child that "succeeds" but produces no output (e.g. model refusal) would hit this path. | Add a test: child finishes with `succeeded` outcome but empty `messages`; assert a placeholder report is generated and forwarded. |
| 10 | Variant default asymmetry | `createParent` sets `variant: "think"`; `session.create` default does not. No test asserts the non-variant default. | If a future change accidentally strips the variant from parent models, the harness would not catch it. | Add an assertion in an existing model-inheritance test that the non-variant default is preserved. |
| 11 | Concurrent hot-reload race untested | Only sequential reloads are tested (stop old → start new). A true concurrent race (both runtimes persisting simultaneously) is not exercised. The epoch guard (item below) mitigates the outcome, but the race itself is unverified. | A regression in the epoch logic would only surface under real concurrent reload. | Add a test: start two runtimes against the same storage, have both persist, and assert the higher-epoch snapshot wins. |

### Operational (not code issues)

| # | Gap | Detail |
|---|-----|--------|
| 11 | Live gateway/provider limits | Free-tier providers (DeepSeek, etc.) return 429s or 20–25 s timeouts. The fallback path handles them, but you will see raw-report notices more often. This is an operational constraint, not a bug. |
| 12 | `FALLBACK_MESSAGE_LIMIT` (160 k) | The fallback truncates joined reports at 160 000 characters. Very large batches with long reports could hit this. Documented in CHEATSHEET; no test exercises the boundary. |

### Fixed (from the 2026-12-25 review)

These issues were identified by the three-subagent review (code-reviewer, architect-reviewer, test-automator) and fixed in the same session:

| Finding | Fix |
|---|---|
| **[HIGH] No epoch on snapshots → stale overwrite under hot-reload** | `persistEpoch` counter incremented on every `serializeState`; restore prefers the higher-epoch snapshot. Legacy snapshots (no epoch) fall back to `savedAt`. |
| **[HIGH] 1s cap on old runtime's final persist** | Removed `Promise.race` with `sleep(1000)`. The old runtime now waits for all `batchTasks` to settle before snapshotting, so its final persist is authoritative. |
| **[HIGH] In-flight manager orphaned across swap** | `batch.managerCreating` promise is now tracked in `batchTasks`, so `stop()` awaits it. An orphaned unhandled rejection can no longer escape. |
| **[MEDIUM] Batch never closes when child outcome is never persisted** | `recoverBatch` now marks children with status `created`/`running` and no terminal outcome as `unknown` after the catch-up loop, so the batch can close and fire its fallback. |
| **[MEDIUM] Report lost on unload mid-`collectReport`** | `record.reported` and `record.status` are set and persisted *before* `collectReport` is called. An unload mid-collect leaves the snapshot with the claim; the new runtime re-collects from the child's outcome. |
| **[MEDIUM] Late-`onEnd` report lost on throw** | `lateChildren.delete()` moved *after* `collectReport` + `deliverLateReport` succeed. If either throws, the entry stays for a replayed end event to retry. |

---

**How to use this list:** work through the items top-to-bottom when you have spare cycles. Items 1, 2, and 7 are the highest-value additions to the harness. Items 6 and 8 are quick wins. Items 9–12 are low-effort, low-risk cleanups.
