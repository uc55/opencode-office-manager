// Office Manager mock harness
//
// Simulates the OpenCode V2 plugin context (session, event, storage, model,
// command) well enough to drive the Office Manager plugin end-to-end:
//   - parent session spawns watched subagents
//   - each subagent's report is collected and forwarded to a hidden
//     office-manager analyst session
//   - the analyst's replies (running updates vs final conclusion) are
//     produced by a per-test `managerBehavior` callback
//   - reloads are simulated by calling the cleanup fn and starting a new
//     plugin instance against the same storage + sessions map
//
// Run: node harness/test.mjs

import assert from "node:assert/strict"

const { default: plugin } = await import("../index.js")

const SENTINEL = Symbol("end")
const RUNTIME_REGISTRY = Symbol.for("opencode.office-manager.runtime")

const DEFAULT_MODELS = [
  { providerID: "gateway", id: "qwen3.8-27b", modelID: "qwen3.8-27b", name: "Qwen 3.8 27B" },
  { providerID: "gateway", id: "qwen3.8-27b-think", modelID: "qwen3.8-27b-think", name: "Qwen3.8 27B (thinking)" },
  { providerID: "opencode", id: "deepseek-v4.1-flash-free", modelID: "deepseek-v4.1-flash-free", name: "DeepSeek V4.1 Flash 1214 Free" },
  { providerID: "opencode", id: "hy4-flash-free", modelID: "hy4-flash-free", name: "HY4 Flash Free" },
  { providerID: "opencode", id: "muse-ember-1.1-free", modelID: "muse-ember-1.1-free", name: "Muse Ember 1.1 Free" },
]

/**
 * Build a valid FINAL CONCLUSION reply that passes the plugin's validation
 * (must contain "FINAL CONCLUSION" and "Executive summary", must not start
 * with "RUNNING ANALYSIS").
 */
const finalMarkdown = (body = "Done.") =>
  `# FINAL CONCLUSION\n\n## 1. Executive summary\n${body}`

let harnessSeq = 0

/** In-memory durable storage that mirrors ctx.storage. */
function createStorage() {
  const map = new Map()
  const snapshots = []
  const clone = (value) => (value === undefined ? undefined : JSON.parse(JSON.stringify(value)))
  return {
    map,
    snapshots,
    async get(key) {
      return clone(map.get(key))
    },
    async set(key, value) {
      const copy = clone(value)
      map.set(key, copy)
      snapshots.push({ key, value: clone(value) })
    },
    async remove(key) {
      map.delete(key)
    },
    async scan() {
      return [...map.entries()]
    },
  }
}

/**
 * Create an isolated plugin harness.
 *
 * @param {object} cfg
 * @param {object} [cfg.options]          Plugin options (minChildren, settleMs, …)
 * @param {Function} [cfg.managerBehavior] ({session, input, managerNumber, totalManagerPrompts, respond, fail}) => void
 * @param {Array}    [cfg.models]         Models returned by ctx.model.list()
 * @param {object}   [cfg.storage]        Shared durable storage (pass the same object across reloads)
 * @param {Map}      [cfg.sessions]       Shared session registry (pass the same object across reloads)
 */
function createHarness({
  location = "C:/work/test",
  options = {},
  managerBehavior,
  models = DEFAULT_MODELS,
  storage = createStorage(),
  sessions = new Map(),
} = {}) {
  const hid = ++harnessSeq
  const promptLog = []
  const createdManagers = []
  const commands = new Map()
  const queue = []
  const waiters = []
  let seq = 0

  const nextId = (prefix) => `${prefix}_${hid}_${++seq}`

  function push(event) {
    if (waiters.length > 0) waiters.shift()(event)
    else queue.push(event)
  }

  async function* stream(signal) {
    while (!signal?.aborted) {
      let item
      if (queue.length > 0) item = queue.shift()
      else {
        item = await new Promise((resolve) => {
          const waiter = (event) => {
            signal?.removeEventListener("abort", onAbort)
            resolve(event)
          }
          const onAbort = () => {
            const index = waiters.indexOf(waiter)
            if (index >= 0) waiters.splice(index, 1)
            resolve(SENTINEL)
          }
          signal?.addEventListener("abort", onAbort, { once: true })
          waiters.push(waiter)
        })
      }
      if (item === SENTINEL || signal?.aborted) return
      yield item
    }
  }

  function publicInfo(session) {
    return {
      id: session.id,
      parentID: session.parentID ?? undefined,
      agent: session.agent,
      title: session.title,
      model: session.model,
      outcome: session.outcome,
      location: session.location,
      metadata: session.metadata,
      permissions: session.permissions,
    }
  }

  const ctx = {
    location: { directory: location },
    options,
    storage,
    event: { subscribe: ({ signal }) => stream(signal) },
    command: {
      async transform(callback) {
        const added = new Map()
        const editor = {
          add(definition) {
            added.set(definition.name, definition)
            commands.set(definition.name, definition)
          },
        }
        callback(editor)
        return {
          async dispose() {
            for (const [name, definition] of added) {
              if (commands.get(name) === definition) commands.delete(name)
            }
          },
        }
      },
    },
    model: {
      async list() {
        return models
      },
    },
    session: {
      async get({ sessionID }) {
        const session = sessions.get(sessionID)
        if (!session) throw new Error(`session not found: ${sessionID}`)
        return publicInfo(session)
      },
      async create(input = {}) {
        const session = {
          id: input.id ?? nextId("ses"),
          parentID: input.parentID ?? null,
          agent: input.agent ?? "build",
          title: input.title ?? "",
          model: input.model ?? { providerID: "gateway", id: "qwen3.8-27b" },
          location: input.location ?? { directory: location },
          metadata: input.metadata,
          permissions: input.permissions,
          messages: [],
        }
        sessions.set(session.id, session)
        if (session.agent === "office-manager") createdManagers.push(session)
        return publicInfo(session)
      },
      async context({ sessionID }) {
        const session = sessions.get(sessionID)
        if (!session) throw new Error(`session not found: ${sessionID}`)
        return session.messages.slice()
      },
      async prompt(input) {
        const session = sessions.get(input.sessionID)
        if (!session) throw new Error(`session not found: ${input.sessionID}`)
        promptLog.push({ ...input })
        session.messages.push({
          id: nextId("msg"),
          type: "user",
          text: input.text,
          metadata: input.metadata,
          delivery: input.delivery,
        })
        if (session.agent === "office-manager") {
          Promise.resolve().then(() => {
            managerBehavior?.({
              session,
              input,
              managerNumber: promptLog.filter((entry) => entry.sessionID === session.id).length,
              totalManagerPrompts: promptLog.filter(
                (entry) => entry.delivery === "queue" && sessions.get(entry.sessionID)?.agent === "office-manager",
              ).length,
              respond: (text) => {
                session.messages.push({
                  id: nextId("msg"),
                  type: "assistant",
                  content: [{ type: "text", text }],
                })
                push({ type: "session.execution.succeeded", data: { sessionID: session.id } })
              },
              fail: (message = "manager crashed") => {
                push({ type: "session.execution.failed", data: { sessionID: session.id, error: { message } } })
              },
            })
          })
        }
      },
    },
  }

  async function start() {
    const cleanup = await plugin.setup(ctx)
    await sleep(20)
    return cleanup
  }

  function createParent(agent = "build", title = "Test parent") {
    const id = nextId("ses")
    const session = {
      id,
      parentID: null,
      agent,
      title,
      model: { providerID: "gateway", id: "qwen3.8-27b", variant: "think" },
      location: { directory: location },
      messages: [],
    }
    sessions.set(id, session)
    return session
  }

  function spawnChild(parentID, agent, title = `${agent} task`) {
    const id = nextId("ses")
    sessions.set(id, {
      id,
      parentID,
      agent,
      title,
      model: { providerID: "gateway", id: "qwen3.8-27b" },
      location: { directory: location },
      messages: [],
    })
    push({ type: "session.created", data: { sessionID: id, parentID, agent, title } })
    push({ type: "session.execution.started", data: { sessionID: id } })
    return sessions.get(id)
  }

  function finishChild(sessionID, text, type = "succeeded", { emit = true } = {}) {
    const session = sessions.get(sessionID)
    if (text) {
      session.messages.push({
        id: nextId("msg"),
        type: "assistant",
        content: [{ type: "text", text }],
      })
    }
    session.outcome = type === "failed" ? "failed" : type === "interrupted" ? "interrupted" : "succeeded"
    if (!emit) return
    if (type === "failed") push({ type: "session.execution.failed", data: { sessionID, error: { message: "subagent exploded" } } })
    else if (type === "interrupted") push({ type: "session.execution.interrupted", data: { sessionID, reason: "user" } })
    else push({ type: "session.execution.succeeded", data: { sessionID } })
  }

  function deleteSession(sessionID) {
    push({ type: "session.deleted", data: { sessionID } })
  }

  /** Emit a terminal event without touching session state (for replay/duplicate tests). */
  function emitEnd(sessionID, type = "succeeded") {
    if (type === "failed") push({ type: "session.execution.failed", data: { sessionID, error: { message: "replayed" } } })
    else if (type === "interrupted") push({ type: "session.execution.interrupted", data: { sessionID, reason: "replayed" } })
    else push({ type: "session.execution.succeeded", data: { sessionID } })
  }

  function managerPrompts() {
    return promptLog.filter((entry) => sessions.get(entry.sessionID)?.agent === "office-manager")
  }

  function parentPrompts(sessionID) {
    return promptLog.filter((entry) => entry.sessionID === sessionID)
  }

  async function invokeTeamCommand(sessionID, text) {
    const definition = commands.get("ag_team")
    assert.ok(definition, "ag_team command should be registered")
    await definition.execute({ sessionID, prompt: { text }, delivery: "queue" })
  }

  return {
    ctx,
    sessions,
    storage,
    promptLog,
    createdManagers,
    commands,
    start,
    createParent,
    spawnChild,
    finishChild,
    deleteSession,
    emitEnd,
    managerPrompts,
    parentPrompts,
    invokeTeamCommand,
    push,
  }
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms))
}

async function until(check, label, timeoutMs = 6000) {
  const started = Date.now()
  while (Date.now() - started < timeoutMs) {
    if (check()) return
    await sleep(10)
  }
  throw new Error(`timed out waiting for: ${label}`)
}

const finalDeliveries = (h, parentID, kind = "final") =>
  h.parentPrompts(parentID).filter((entry) => entry.metadata?.officeManager?.kind === kind)

/** Reset the shared runtime registry to simulate a fresh process. */
function resetRuntime() {
  const reg = globalThis[RUNTIME_REGISTRY]
  reg.lastState = null
  reg.pendingManagerModels.clear()
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

async function testTwoSubagentsIncremental() {
  const h = createHarness({
    options: { settleMs: 40 },
    managerBehavior: ({ respond, input }) => {
      if (input.text.includes("FINAL REPORT RECEIVED")) {
        respond(finalMarkdown("FINAL: one high severity issue; add tests; verify null check."))
      } else {
        respond("Running analysis: A found a null-check issue.")
      }
    },
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    const b = h.spawnChild(parent.id, "test-automator", "Add tests")

    h.finishChild(a.id, "CODE-REVIEWER REPORT: Foo.java:42 null deref, high severity.")
    await until(() => h.managerPrompts().length === 1, "first progress prompt")
    const progress = h.managerPrompts()[0].text
    assert.match(progress, /RUNNING UPDATE - NOT THE FINAL REPORT YET/)
    assert.match(progress, /Report 1 of 2/)
    assert.match(progress, /Still pending: 1 running, 0 queued/)
    assert.match(progress, /CODE-REVIEWER REPORT: Foo\.java:42/)
    assert.equal(
      h.parentPrompts(parent.id).filter((entry) => entry.metadata?.officeManager?.kind !== "status").length,
      0,
      "no early final/fallback delivery to parent (status notifications are OK)",
    )

    await until(
      () => h.createdManagers.length === 1 && h.sessions.get(h.createdManagers[0].id).messages.length >= 2,
      "manager reply sent",
    )
    await sleep(80)
    assert.equal(h.managerPrompts().length, 1, "waits for remaining report")

    h.finishChild(b.id, "TEST-AUTOMATOR REPORT: missing FooTest at FooTest.java:10.")
    await until(() => h.managerPrompts().length === 2, "final prompt")
    const finalPrompt = h.managerPrompts()[1].text
    assert.match(finalPrompt, /FINAL REPORT RECEIVED - NO OTHER KNOWN REPORT IS PENDING/)
    assert.match(finalPrompt, /last expected report/i)
    assert.match(finalPrompt, /Report 2 of 2/)
    assert.match(finalPrompt, /TEST-AUTOMATOR REPORT: missing FooTest/)
    assert.doesNotMatch(finalPrompt, /outdated/)

    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "final delivery to parent",
    )
    const delivery = h.parentPrompts(parent.id).find((entry) => entry.metadata?.officeManager?.kind === "final")
    assert.equal(delivery.delivery, "queue")
    assert.equal(delivery.metadata.officeManager.kind, "final")
    assert.equal(delivery.metadata.officeManager.reports, 2)
    assert.match(delivery.text, /# FINAL CONCLUSION/)
    assert.match(delivery.text, /Executive summary/)
    assert.match(delivery.text, /one high severity issue/)
    assert.doesNotMatch(delivery.text, /Running analysis/i)
    assert.equal(h.createdManagers.length, 1, "single manager session per batch")
    const manager = h.createdManagers[0]
    assert.equal(manager.agent, "office-manager")
    assert.deepEqual(manager.permissions, [{ action: "*", resource: "*", effect: "deny" }])
    console.log("PASS two subagents: incremental analysis + final conclusion")
  } finally {
    await cleanup()
  }
}

async function testSingleChildSkipped() {
  const h = createHarness({
    options: { minChildren: 2, settleMs: 30 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Second batch conclusion.") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    h.finishChild(a.id, "CODE-REVIEWER REPORT: only one subagent.")
    await sleep(120)
    assert.equal(h.createdManagers.length, 0, "no manager for a single subagent")
    assert.equal(
      h.parentPrompts(parent.id).filter((entry) => entry.metadata?.officeManager?.kind !== "status").length,
      0,
      "no final/fallback for a single subagent (status notification is OK)",
    )

    const b = h.spawnChild(parent.id, "code-reviewer", "Review two A")
    const c = h.spawnChild(parent.id, "debugger", "Debug two B")
    h.finishChild(b.id, "B report")
    h.finishChild(c.id, "C report")
    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "new batch final delivery",
    )
    assert.equal(h.createdManagers.length, 1)
    console.log("PASS single child skipped, next multi-child batch still managed")
  } finally {
    await cleanup()
  }
}

async function testLateSiblingRevision() {
  const heldResponds = []
  const h = createHarness({
    options: { minChildren: 2, settleMs: 30 },
    managerBehavior: ({ respond, input }) => {
      if (input.text.includes("FINAL REPORT RECEIVED")) {
        heldResponds.push({ respond, input })
        return
      }
      respond("Running analysis.")
    },
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    const b = h.spawnChild(parent.id, "test-automator", "Add tests")
    h.finishChild(a.id, "A report")
    await until(() => h.managerPrompts().length === 1, "A progress prompt")
    h.finishChild(b.id, "B report")
    await until(() => heldResponds.length === 1, "first final prompt held")
    assert.match(h.managerPrompts()[1].text, /last expected report/i)

    // New sibling D shows up while the manager is still writing the conclusion.
    const d = h.spawnChild(parent.id, "debugger", "Debug D")
    h.finishChild(d.id, "Report D.")
    await sleep(40)

    heldResponds[0].respond(finalMarkdown("OLD CONCLUSION from A+B only"))

    await until(() => heldResponds.length === 2, "revised final prompt held")
    const revised = h.managerPrompts()[2].text
    assert.match(revised, /outdated/i)
    assert.match(revised, /Report D\./)
    assert.equal(
      h.parentPrompts(parent.id).filter((entry) => entry.metadata?.officeManager?.kind === "final").length,
      0,
      "old conclusion must not reach parent (status notifications are OK)",
    )

    heldResponds[1].respond(finalMarkdown("NEW CONCLUSION including A, B and D"))

    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "revised delivery",
    )
    const delivery = h.parentPrompts(parent.id).find((entry) => entry.metadata?.officeManager?.kind === "final").text
    assert.match(delivery, /NEW CONCLUSION including A, B and D/)
    console.log("PASS late sibling triggers a revised final conclusion")
  } finally {
    await cleanup()
  }
}

async function testManagerFailureFallback() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ fail }) => fail("gateway timeout"),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    const b = h.spawnChild(parent.id, "debugger", "Debug task")
    h.finishChild(a.id, "A REPORT BODY alpha")
    h.finishChild(b.id, "B REPORT BODY beta")
    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "fallback"),
      "fallback delivery",
    )
    const delivery = h.parentPrompts(parent.id).find((entry) => entry.metadata?.officeManager?.kind === "fallback")
    assert.match(delivery.text, /\[Office Manager - analysis unavailable\]/)
    assert.match(delivery.text, /gateway timeout/)
    assert.match(delivery.text, /A REPORT BODY alpha/)
    assert.match(delivery.text, /B REPORT BODY beta/)
    console.log("PASS manager failure falls back to raw reports")
  } finally {
    await cleanup()
  }
}

async function testFailedChildPlaceholder() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    const b = h.spawnChild(parent.id, "test-automator", "Add tests")
    h.finishChild(a.id, "Partial review output.", "failed")
    h.finishChild(b.id, "", "interrupted")
    await until(() => h.managerPrompts().length === 1, "progress prompt")
    await until(() => h.managerPrompts().length === 2, "final prompt")
    assert.match(h.managerPrompts()[0].text, /Outcome: failed/)
    assert.match(h.managerPrompts()[0].text, /The subagent failed: subagent exploded/)
    assert.match(h.managerPrompts()[0].text, /Partial review output\./)
    assert.match(h.managerPrompts()[1].text, /Outcome: interrupted/)
    assert.match(h.managerPrompts()[1].text, /interrupted before finishing/)
    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "delivery after failed/interrupted child",
    )
    console.log("PASS failed and interrupted child reports are still forwarded")
  } finally {
    await cleanup()
  }
}

async function testDuplicateInstancesGuarded() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion once") : "Running analysis."),
  })
  const cleanup1 = await h.start()
  const cleanup2 = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    const b = h.spawnChild(parent.id, "debugger", "Debug task")
    h.finishChild(a.id, "A report dup")
    h.finishChild(b.id, "B report dup")
    await until(() => h.managerPrompts().length === 1, "only one progress prompt")
    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "only one final delivery",
    )
    assert.equal(h.createdManagers.length, 1, "duplicate instances must not create duplicate managers")
    assert.equal(h.managerPrompts().length, 2, "only one manager conversation (progress + final)")
    assert.equal(
      h.parentPrompts(parent.id).filter((entry) => entry.metadata?.officeManager?.kind === "final").length,
      1,
      "only one final delivery (status notifications are OK)",
    )
    console.log("PASS duplicate plugin instances are collapsed per location")
  } finally {
    await cleanup2()
    await cleanup1()
  }
}

async function testUnwatchedAndNestedIgnored() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const rogue = h.spawnChild(parent.id, "rogue-agent", "Rogue task")
    h.finishChild(rogue.id, "rogue report")
    await sleep(100)
    assert.equal(h.createdManagers.length, 0, "unwatched agent ignored")
    assert.equal(h.managerPrompts().length, 0, "no manager prompts for unwatched agent")

    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    h.finishChild(a.id, "A report nested test")
    const nested = h.spawnChild(a.id, "test-automator", "Nested test")
    h.finishChild(nested.id, "nested report")
    await sleep(100)
    assert.equal(h.managerPrompts().length, 0, "nested subagent not treated as batch member")
    assert.equal(h.createdManagers.length, 0, "no manager yet (a is single-child)")

    // b and c finish together so they form a 2-child batch.
    const b = h.spawnChild(parent.id, "debugger", "Debug task B")
    const c = h.spawnChild(parent.id, "test-automator", "Test task C")
    h.finishChild(b.id, "B report real")
    h.finishChild(c.id, "C report real")
    await until(() => h.parentPrompts(parent.id).length === 1, "final delivery for real batch")
    const prompts = h.managerPrompts().map((entry) => entry.text).join("\n")
    assert.doesNotMatch(prompts, /rogue report/)
    assert.doesNotMatch(prompts, /nested report/)
    console.log("PASS unwatched agents and nested subagents are ignored")
  } finally {
    await cleanup()
  }
}

async function testParentDeletedClosesBatch() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review code")
    const b = h.spawnChild(parent.id, "debugger", "Debug task")
    h.finishChild(a.id, "A report deleted parent")
    await until(() => h.managerPrompts().length === 1, "progress prompt")
    h.deleteSession(parent.id)
    h.finishChild(b.id, "B report should be dropped")
    await sleep(80)
    assert.equal(
      h.parentPrompts(parent.id).filter((entry) => entry.metadata?.officeManager?.kind !== "status").length,
      0,
      "no final/fallback delivery to deleted parent (status notifications are OK)",
    )
    console.log("PASS parent deletion closes the batch")
  } finally {
    await cleanup()
  }
}

async function testTeamCommandModelOverride() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("FINAL with flash") : "Running with flash."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    await h.invokeTeamCommand(parent.id, "--model opencode/deepseek-v4.1-flash-free review the plugin")
    const commandPrompt = h.parentPrompts(parent.id)[0]
    assert.match(commandPrompt.text, /review the plugin/)
    assert.doesNotMatch(commandPrompt.text, /--model/)
    assert.match(commandPrompt.text, /model: "opencode\/deepseek-v4\.1-flash-free"/)
    assert.equal(commandPrompt.metadata.officeManager.kind, "team-command")

    const a = h.spawnChild(parent.id, "code-reviewer", "Review plugin")
    const b = h.spawnChild(parent.id, "debugger", "Debug plugin")
    h.finishChild(a.id, "A plugin report")
    h.finishChild(b.id, "B plugin report")
    await until(() => h.createdManagers.length === 1, "manager created with override")
    assert.deepEqual(h.createdManagers[0].model, { providerID: "opencode", id: "deepseek-v4.1-flash-free" })
    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "final delivered",
    )
    const finalEntry = h.parentPrompts(parent.id).find((entry) => entry.metadata?.officeManager?.kind === "final")
    assert.match(finalEntry.text, /FINAL with flash/)
    console.log("PASS /ag_team --model selects Office Manager model and strips the flag")
  } finally {
    await cleanup()
  }
}

async function testTeamCommandDefaultAndReset() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    await h.invokeTeamCommand(parent.id, "--model deepseek-v4.1-flash-free#max first task")
    await h.invokeTeamCommand(parent.id, "second task")
    const prompts = h.parentPrompts(parent.id)
    assert.match(prompts[0].text, /model: "opencode\/deepseek-v4\.1-flash-free#max"/)
    assert.doesNotMatch(prompts[1].text, /Use model/, "second command has no model flag")

    const a = h.spawnChild(parent.id, "code-reviewer", "First task")
    const b = h.spawnChild(parent.id, "debugger", "First task B")
    h.finishChild(a.id, "First A")
    h.finishChild(b.id, "First B")
    await until(() => h.createdManagers.length === 1, "manager created")
    assert.deepEqual(h.createdManagers[0].model, { providerID: "gateway", id: "qwen3.8-27b", variant: "think" })
    await until(
      () => h.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "final delivered",
    )
    console.log("PASS /ag_team without --model inherits parent model; unique id + variant resolves")
  } finally {
    await cleanup()
  }
}

async function testTeamCommandInvalidModel() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond }) => respond(finalMarkdown("unused")),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Team lead")
    await assert.rejects(() => h.invokeTeamCommand(parent.id, "--model bad-provider/bad-model do review"), /unknown model/)
    await assert.rejects(() => h.invokeTeamCommand(parent.id, "do review --model"), /needs a value/)
    assert.equal(h.parentPrompts(parent.id).length, 0, "no prompt sent on validation error")
    await assert.rejects(() => h.invokeTeamCommand(parent.id, "--model does-not-exist"), /unknown model/)
    assert.equal(h.parentPrompts(parent.id).length, 0)
    await h.invokeTeamCommand(parent.id, "review --model default")
    assert.equal(h.parentPrompts(parent.id).length, 1)
    assert.doesNotMatch(h.parentPrompts(parent.id)[0].text, /Use model/)
    console.log("PASS invalid /ag_team --model is rejected before prompting; default resets")
  } finally {
    await cleanup()
  }
}

async function testTeamCommandDisposedOnCleanup() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond }) => respond(finalMarkdown("unused")),
  })
  const cleanup = await h.start()
  assert.ok(h.commands.get("ag_team"), "command registered before cleanup")
  await cleanup()
  assert.equal(h.commands.get("ag_team"), undefined, "command removed on cleanup")
  console.log("PASS ag_team command registration is disposed on cleanup")
}

async function testTeamCommandAliasesAndFuzzy() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const cases = [
      ["flash", "opencode/deepseek-v4.1-flash-free"],
      ["flash#max", "opencode/deepseek-v4.1-flash-free#max"],
      ["dataman", "gateway/qwen3.8-27b"],
      ["muse-ember", "opencode/muse-ember-1.1-free"],
      ["hy4", "opencode/hy4-flash-free"],
    ]
    const results = []
    for (const [text, expected] of cases) {
      const p = h.createParent("build", `Alias ${text}`)
      await h.invokeTeamCommand(p.id, text)
      await until(
        () => h.createdManagers.some((manager) => manager.metadata?.officeManager?.parentID === p.id),
        `alias ${text}`,
      )
      results.push([text, h.createdManagers.find((manager) => manager.metadata?.officeManager?.parentID === p.id).model])
    }
    assert.equal(results.length, cases.length, "every alias case must be exercised")
    for (const [text, model, expected] of results.map(([t, m], i) => [t, m, cases[i][1]])) {
      assert.equal(modelToStringOf(model), expected, `alias ${text} resolved to wrong model`)
    }
    function modelToStringOf(model) {
      return model.variant ? `${model.providerID}/${model.id}#${model.variant}` : `${model.providerID}/${model.id}`
    }
    console.log("PASS /ag_team aliases (flash, flash#max, dataman) and unique ids/prefixes resolve")
  } finally {
    await cleanup()
  }
}

async function testTeamCommandCustomAliases() {
  const h = createHarness({
    options: { settleMs: 25, modelAliases: { fast: "opencode/muse-ember-1.1-free", flash: "gateway/qwen3.8-27b" } },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const p1 = h.createParent("build", "Custom alias")
    await h.invokeTeamCommand(p1.id, "-m fast review")
    assert.match(h.parentPrompts(p1.id).at(-1).text, /model: "opencode\/muse-ember-1\.1-free"/)
    const a1 = h.spawnChild(p1.id, "code-reviewer", "A1")
    const b1 = h.spawnChild(p1.id, "debugger", "B1")
    h.finishChild(a1.id, "A1")
    h.finishChild(b1.id, "B1")
    await until(() => h.createdManagers.length === 1, "custom alias manager")
    assert.deepEqual(h.createdManagers[0].model, { providerID: "opencode", id: "muse-ember-1.1-free" })

    const p2 = h.createParent("build", "Override alias")
    await h.invokeTeamCommand(p2.id, "-m flash review")
    assert.match(h.parentPrompts(p2.id).at(-1).text, /model: "gateway\/qwen3\.8-27b"/)
    const a2 = h.spawnChild(p2.id, "code-reviewer", "A2")
    const b2 = h.spawnChild(p2.id, "debugger", "B2")
    h.finishChild(a2.id, "A2")
    h.finishChild(b2.id, "B2")
    await until(() => h.createdManagers.length === 2, "override alias manager")
    assert.deepEqual(h.createdManagers[1].model, { providerID: "gateway", id: "qwen3.8-27b" })

    const h2 = createHarness({
      options: { settleMs: 25, modelAliases: { flash: null } },
      managerBehavior: ({ respond, input }) =>
        respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Conclusion") : "Running analysis."),
    })
    const cleanup2 = await h2.start()
    try {
      const p = h2.createParent("build", "Removed alias")
      await assert.rejects(() => h2.invokeTeamCommand(p.id, "-m flash review"), /unknown model|is ambiguous/)
    } finally {
      await cleanup2()
    }
    console.log("PASS custom/overridden modelAliases options work (and null removes one)")
  } finally {
    await cleanup()
  }
}

async function testReloadMidBatchRecoversAndDelivers() {
  const storage = createStorage()
  const sessions = new Map()
  const h1 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("RECOVERED FINAL CONCLUSION") : "progress ok"),
  })
  const cleanup1 = await h1.start()
  const h2 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("RECOVERED FINAL CONCLUSION") : "progress ok"),
  })
  try {
    const parent = h1.createParent("build", "Reload parent")
    const a = h1.spawnChild(parent.id, "code-reviewer", "Review reload")
    const b = h1.spawnChild(parent.id, "debugger", "Debug reload")
    h1.finishChild(a.id, "Report A before reload.")
    await until(() => h1.managerPrompts().length === 1, "progress before reload")
    await cleanup1()
    resetRuntime()

    h1.finishChild(b.id, "Report B after reload.", "succeeded", { emit: false })

    await h2.start()
    await until(
      () => h2.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "final delivery after reload",
    )
    const delivery = h2.parentPrompts(parent.id).find((entry) => entry.metadata?.officeManager?.kind === "final")
    assert.match(delivery.text, /RECOVERED FINAL CONCLUSION/)
    assert.equal(h2.createdManagers.length, 0, "restored batch reuses the existing Office Manager session")
    assert.equal(h2.managerPrompts().length, 1, "only the final prompt was sent by the new runtime")
    assert.match(h2.managerPrompts()[0].text, /Report 2 of 2/)
    assert.match(h2.managerPrompts()[0].text, /Report B after reload\./)
    console.log("PASS reload mid-batch restores the batch, reuses the manager, and delivers the final conclusion")
  } finally {
    try {
      await h2.start()
    } catch {
      /* already started */
    }
  }
}

async function testOfflineFinishedChildrenRecovered() {
  const storage = createStorage()
  const sessions = new Map()
  const makeHarness = () =>
    createHarness({
      options: { settleMs: 25 },
      storage,
      sessions,
      managerBehavior: ({ respond, input }) =>
        respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("OFFLINE RECOVERY CONCLUSION") : "running analysis"),
    })
  const h1 = makeHarness()
  const cleanup1 = await h1.start()
  let h2 = null
  let cleanup2 = null
  try {
    const parent = h1.createParent("build", "Offline recovery parent")
    // Spawn both children while h1 is live so they are tracked in the batch.
    const a = h1.spawnChild(parent.id, "code-reviewer", "Review offline")
    const b = h1.spawnChild(parent.id, "debugger", "Debug offline")
    // Give the runtime time to track them, then unload before any report.
    await sleep(50)
    // Finish both children offline (no events emitted).
    h1.finishChild(a.id, "Report A offline.", "succeeded", { emit: false })
    h1.finishChild(b.id, "Report B offline.", "succeeded", { emit: false })
    await cleanup1()
    resetRuntime()

    h2 = makeHarness()
    cleanup2 = await h2.start()
    await until(
      () => parent.messages.some((m) => m.metadata?.officeManager?.kind === "final"),
      "offline recovery final delivery",
    )
    const delivery = parent.messages.find((m) => m.metadata?.officeManager?.kind === "final")
    assert.match(delivery.text, /OFFLINE RECOVERY CONCLUSION/)
    const prompts = [...h1.managerPrompts(), ...h2.managerPrompts()].map((entry) => entry.text).join("\n")
    assert.match(prompts, /Report A offline\./)
    assert.match(prompts, /Report B offline\./)
    console.log("PASS reports finished while offline are probed from session outcome and analyzed after restart")
  } finally {
    if (cleanup2) await cleanup2()
  }
}

async function testReloadDuringFinalReplyReasksManager() {
  const storage = createStorage()
  const sessions = new Map()
  let heldRespond = null
  const h1 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond, input }) => {
      if (input.text.includes("FINAL REPORT RECEIVED")) {
        heldRespond = { respond, input }
        return
      }
      respond("progress")
    },
  })
  const cleanup1 = await h1.start()
  const h2 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("REASKED FINAL") : "running analysis"),
  })
  try {
    const parent = h1.createParent("build", "Reask parent")
    const a = h1.spawnChild(parent.id, "code-reviewer", "Review reask")
    const b = h1.spawnChild(parent.id, "debugger", "Debug reask")
    h1.finishChild(a.id, "Report A reask")
    await until(() => h1.managerPrompts().length === 1, "progress prompt")
    h1.finishChild(b.id, "Report B reask")
    await until(() => h1.managerPrompts().length === 2, "final prompt in flight")
    await cleanup1()
    resetRuntime()

    await h2.start()
    await until(() => h2.parentPrompts(parent.id).length === 1, "reasked final delivery")
    const delivery = h2.parentPrompts(parent.id)[0]
    assert.match(delivery.text, /REASKED FINAL/)
    assert.equal(h2.createdManagers.length, 0, "existing manager session reused after reload")
    assert.equal(h2.managerPrompts().length, 1, "the interrupted report is re-asked once")
    assert.match(h2.managerPrompts()[0].text, /FINAL REPORT RECEIVED/)
    assert.match(h2.managerPrompts()[0].text, /Report 2 of 2/)
    assert.match(h2.managerPrompts()[0].text, /Report B reask/)
    console.log("PASS a report interrupted while the manager was replying is re-asked after reload")
  } finally {
    try {
      await h2.start()
    } catch {
      /* already started */
    }
  }
}

async function testPendingModelChoiceSurvivesRestart() {
  const storage = createStorage()
  const sessions = new Map()
  const h1 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond }) => respond(finalMarkdown("unused")),
  })
  const cleanup1 = await h1.start()
  const h2 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("FLASH FINAL") : "progress flash"),
  })
  try {
    const parent = h1.createParent("build", "Pending model parent")
    await h1.invokeTeamCommand(parent.id, "--model flash review the module")
    await cleanup1()
    resetRuntime()

    const a = h2.spawnChild(parent.id, "code-reviewer", "Review module")
    const b = h2.spawnChild(parent.id, "debugger", "Debug module")
    h2.finishChild(a.id, "A module")
    h2.finishChild(b.id, "B module")
    await h2.start()
    await until(
      () =>
        h2.createdManagers.length === 1 &&
        h2.parentPrompts(parent.id).some((entry) => entry.metadata?.officeManager?.kind === "final"),
      "final after restart",
    )
    assert.deepEqual(h2.createdManagers[0].model, { providerID: "opencode", id: "deepseek-v4.1-flash-free" })
    assert.match(
      h2.parentPrompts(parent.id).find((entry) => entry.metadata?.officeManager?.kind === "final").text,
      /FLASH FINAL/,
    )
    console.log("PASS /ag_team --model choice survives a server restart before the manager starts")
  } finally {
    try {
      await h2.start()
    } catch {
      /* already started */
    }
  }
}

// ---------------------------------------------------------------------------
// New regression tests (from the review report fixes)
// ---------------------------------------------------------------------------

async function testModelOverrideDoesNotLeakAcrossBatches() {
  const h = createHarness({
    options: { settleMs: 25, minChildren: 2 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Batch done") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Model scope")

    await h.invokeTeamCommand(parent.id, "--model flash first task")
    let a = h.spawnChild(parent.id, "code-reviewer")
    let b = h.spawnChild(parent.id, "debugger")
    h.finishChild(a.id, "First A")
    h.finishChild(b.id, "First B")
    await until(() => h.createdManagers.length === 1 && finalDeliveries(h, parent.id).length === 1, "batch 1 final")
    assert.deepEqual(h.createdManagers[0].model, { providerID: "opencode", id: "deepseek-v4.1-flash-free" })

    await h.invokeTeamCommand(parent.id, "second task")
    a = h.spawnChild(parent.id, "code-reviewer")
    b = h.spawnChild(parent.id, "debugger")
    h.finishChild(a.id, "Second A")
    h.finishChild(b.id, "Second B")
    await until(() => h.createdManagers.length === 2 && finalDeliveries(h, parent.id).length === 2, "batch 2 final")
    assert.deepEqual(h.createdManagers[1].model, { providerID: "gateway", id: "qwen3.8-27b", variant: "think" })

    // A single-child batch closes without a manager; its override must die with it.
    await h.invokeTeamCommand(parent.id, "--model flash single child task")
    const solo = h.spawnChild(parent.id, "code-reviewer")
    h.finishChild(solo.id, "Solo report.")
    await sleep(120)
    assert.equal(h.createdManagers.length, 2, "single-child batch creates no manager")

    await h.invokeTeamCommand(parent.id, "fourth task")
    a = h.spawnChild(parent.id, "code-reviewer")
    b = h.spawnChild(parent.id, "debugger")
    h.finishChild(a.id, "Fourth A")
    h.finishChild(b.id, "Fourth B")
    await until(() => h.createdManagers.length === 3 && finalDeliveries(h, parent.id).length === 3, "batch 4 final")
    assert.deepEqual(h.createdManagers[2].model, { providerID: "gateway", id: "qwen3.8-27b", variant: "think" })

    // A no-flag command replaces an earlier unconsumed override reservation.
    const p2 = h.createParent("build", "No flag resets")
    await h.invokeTeamCommand(p2.id, "--model flash stale choice")
    await h.invokeTeamCommand(p2.id, "fresh task without model")
    a = h.spawnChild(p2.id, "code-reviewer")
    b = h.spawnChild(p2.id, "debugger")
    h.finishChild(a.id, "P2 A")
    h.finishChild(b.id, "P2 B")
    await until(() => h.createdManagers.length === 4 && finalDeliveries(h, p2.id).length === 1, "no-flag reset final")
    assert.deepEqual(h.createdManagers[3].model, { providerID: "gateway", id: "qwen3.8-27b", variant: "think" })
    console.log("PASS --model override is scoped to its batch (including early-closed singles) and a no-flag command clears stale choices")
  } finally {
    await cleanup()
  }
}

async function testOverlappingBatchSealsOldAndIsolatesModel() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("Batch final") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Overlap")
    await h.invokeTeamCommand(parent.id, "--model flash first task")
    const a = h.spawnChild(parent.id, "code-reviewer", "Task A")
    const b = h.spawnChild(parent.id, "debugger", "Task B")
    h.finishChild(a.id, "REPORT A ONLY")
    await until(() => h.managerPrompts().length === 1, "first batch progress prompt")
    await sleep(60)

    await h.invokeTeamCommand(parent.id, "--model dataman second task")
    const c = h.spawnChild(parent.id, "test-automator", "Task C")
    const d = h.spawnChild(parent.id, "performance-engineer", "Task D")
    h.finishChild(b.id, "REPORT B ONLY")
    h.finishChild(c.id, "REPORT C ONLY")
    h.finishChild(d.id, "REPORT D ONLY")
    await until(
      () => h.createdManagers.length === 2 && finalDeliveries(h, parent.id).length === 2,
      "both overlapping batches final",
    )
    assert.deepEqual(h.createdManagers[0].model, { providerID: "opencode", id: "deepseek-v4.1-flash-free" })
    assert.deepEqual(h.createdManagers[1].model, { providerID: "gateway", id: "qwen3.8-27b" })
    const m1 = h
      .managerPrompts()
      .filter((entry) => entry.sessionID === h.createdManagers[0].id)
      .map((entry) => entry.text)
      .join("\n")
    const m2 = h
      .managerPrompts()
      .filter((entry) => entry.sessionID === h.createdManagers[1].id)
      .map((entry) => entry.text)
      .join("\n")
    assert.match(m1, /REPORT A ONLY/)
    assert.match(m1, /REPORT B ONLY/)
    assert.doesNotMatch(m1, /REPORT C ONLY|REPORT D ONLY/)
    assert.match(m2, /REPORT C ONLY/)
    assert.match(m2, /REPORT D ONLY/)
    assert.doesNotMatch(m2, /REPORT A ONLY|REPORT B ONLY/)
    console.log("PASS overlapping batches on one parent are sealed and isolated with their own model and reports")
  } finally {
    await cleanup()
  }
}

async function testFinalReplyValidationAndCorrection() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) => {
      if (input.text.includes("Your previous reply was not a FINAL CONCLUSION")) {
        respond(finalMarkdown("CORRECTED FINAL"))
      } else if (input.text.includes("FINAL REPORT RECEIVED")) {
        respond("RUNNING ANALYSIS: not ready to finalize")
      } else {
        respond("Running analysis.")
      }
    },
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Validation")
    const a = h.spawnChild(parent.id, "code-reviewer")
    const b = h.spawnChild(parent.id, "debugger")
    h.finishChild(a.id, "A report.")
    h.finishChild(b.id, "B report.")
    await until(() => finalDeliveries(h, parent.id).length === 1, "corrected final delivery")
    const delivery = finalDeliveries(h, parent.id)[0]
    assert.match(delivery.text, /CORRECTED FINAL/)
    assert.equal(h.managerPrompts().length, 3, "progress, final attempt, correction attempt")
    assert.match(h.managerPrompts()[2].text, /Your previous reply was not a FINAL CONCLUSION/)
    console.log("PASS a RUNNING ANALYSIS reply to a final prompt is re-asked once and the corrected conclusion is delivered")
  } finally {
    await cleanup()
  }

  const h2 = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) => {
      if (input.text.includes("Your previous reply was not a FINAL CONCLUSION")) {
        respond("RUNNING ANALYSIS: still not ready")
      } else if (input.text.includes("FINAL REPORT RECEIVED")) {
        respond("RUNNING ANALYSIS: never final")
      } else {
        respond("Running analysis.")
      }
    },
  })
  const cleanup2 = await h2.start()
  try {
    const parent = h2.createParent("build", "Invalid twice")
    const a = h2.spawnChild(parent.id, "code-reviewer")
    const b = h2.spawnChild(parent.id, "debugger")
    h2.finishChild(a.id, "A report raw.")
    h2.finishChild(b.id, "B report raw.")
    await until(() => finalDeliveries(h2, parent.id, "fallback").length === 1, "fallback after invalid twice")
    const fallback = finalDeliveries(h2, parent.id, "fallback")[0]
    assert.match(fallback.text, /did not return a formatted FINAL CONCLUSION after re-asking/)
    assert.match(fallback.text, /A report raw\./)
    assert.match(fallback.text, /B report raw\./)
    assert.equal(finalDeliveries(h2, parent.id, "final").length, 0)
    console.log("PASS an analyst that never returns a FINAL CONCLUSION falls back to raw reports")
  } finally {
    await cleanup2()
  }
}

async function testStoredConclusionRecoveryIsExactlyOnce() {
  const STATE_KEY = "office-manager.runtime-state"
  const PENDING_KEY = "office-manager.pending-models"
  const storage = createStorage()
  const sessions = new Map()
  const body = "UNIQUE STORED FINAL"
  const h1 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown(body) : "Running analysis."),
  })
  const cleanup1 = await h1.start()
  let h2 = null
  let cleanup2 = null
  try {
    const parent = h1.createParent("build", "Exactly once")
    const a = h1.spawnChild(parent.id, "code-reviewer", "Code task")
    const b = h1.spawnChild(parent.id, "debugger", "Debug task")
    h1.finishChild(a.id, "Report A.")
    h1.finishChild(b.id, "Report B.")
    await until(() => finalDeliveries(h1, parent.id).length === 1, "first delivery")
    const pending = storage.snapshots
      .filter(
        (entry) =>
          entry.key === STATE_KEY &&
          entry.value.batches?.some((batch) => batch.conclusion && !batch.conclusion.delivered),
      )
      .at(-1)
    assert.ok(pending, "a snapshot with a stored, undelivered conclusion was persisted")
    await cleanup1()
    resetRuntime()

    async function startRecovery(removeDelivery) {
      const reg = globalThis[RUNTIME_REGISTRY]
      reg.lastState = null
      reg.pendingManagerModels.clear()
      if (removeDelivery) {
        parent.messages = parent.messages.filter((message) => message.metadata?.officeManager?.kind !== "final")
      }
      await storage.set(STATE_KEY, JSON.parse(JSON.stringify(pending.value)))
      storage.map.delete(PENDING_KEY)
      h2 = createHarness({
        options: { settleMs: 25 },
        storage,
        sessions,
        managerBehavior: ({ respond, input }) =>
          respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("SHOULD NOT BE ASKED AGAIN") : "Running analysis."),
      })
      cleanup2 = await h2.start()
    }

    // Crash after the parent received the conclusion but before delivery/close
    // was persisted: recovery must detect the existing delivery.
    await startRecovery(false)
    await until(() => !storage.map.has(STATE_KEY), "recovered delivered batch closed")
    await sleep(50)
    assert.equal(finalDeliveries(h2, parent.id).length, 0, "already-delivered conclusion must not be sent again")
    assert.equal(h2.managerPrompts().length, 0, "the analyst must not be asked again")
    assert.equal(h2.createdManagers.length, 0, "existing analyst session is reused")
    await cleanup2()
    cleanup2 = null

    // Crash before the parent received the stored conclusion: recovery delivers
    // the stored text once without re-asking the analyst.
    await startRecovery(true)
    await until(() => finalDeliveries(h2, parent.id).length === 1, "stored conclusion delivered once")
    const recovered = finalDeliveries(h2, parent.id)[0]
    assert.match(recovered.text, new RegExp(body))
    assert.equal(recovered.metadata.officeManager.version, 1)
    assert.equal(h2.managerPrompts().length, 0, "stored conclusion must not be re-asked")
    assert.equal(h2.createdManagers.length, 0)
    await sleep(50)
    assert.equal(finalDeliveries(h2, parent.id).length, 1, "no duplicate delivery after recovery")
    console.log("PASS stored final conclusions recover exactly once: no duplicate when delivered, no re-ask when pending")
  } finally {
    if (cleanup2) await cleanup2()
    await cleanup1()
  }
}

async function testLateReportSurvivesReload() {
  const storage = createStorage()
  const sessions = new Map()
  const h1 = createHarness({
    options: { settleMs: 25 },
    storage,
    sessions,
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("unused") : "Running analysis."),
  })
  const cleanup1 = await h1.start()
  let h2 = null
  let cleanup2 = null
  try {
    const parent = h1.createParent("build", "Late report")
    const originalCreate = h1.ctx.session.create.bind(h1.ctx.session)
    h1.ctx.session.create = async (input = {}) => {
      if (input.agent === "office-manager") throw new Error("analyst unavailable in test")
      return originalCreate(input)
    }
    const a = h1.spawnChild(parent.id, "code-reviewer", "Review A")
    const b = h1.spawnChild(parent.id, "debugger", "Debug B")
    h1.finishChild(a.id, "REPORT A FIRST")
    await until(() => finalDeliveries(h1, parent.id, "fallback").length === 1, "fallback after analyst failure")
    assert.equal(finalDeliveries(h1, parent.id, "late-report").length, 0, "B is still running")
    await cleanup1()
    resetRuntime()

    // B finishes while the plugin is unloaded; the late report must survive.
    h1.finishChild(b.id, "LATE DEBUG REPORT B", "succeeded", { emit: false })
    const reg = globalThis[RUNTIME_REGISTRY]
    reg.lastState = null
    reg.pendingManagerModels.clear()
    h2 = createHarness({
      options: { settleMs: 25 },
      storage,
      sessions,
      managerBehavior: ({ respond }) => respond(finalMarkdown("unused")),
    })
    cleanup2 = await h2.start()
    await until(() => finalDeliveries(h2, parent.id, "late-report").length === 1, "late report after restart")
    const late = finalDeliveries(h2, parent.id, "late-report")[0]
    assert.match(late.text, /^\[Office Manager - late subagent report\]/)
    assert.match(late.text, /LATE DEBUG REPORT B/)
    assert.match(late.text, /fallback delivered/)
    console.log("PASS a report finishing after its batch closed is delivered as a late-report notice, even across reload")
  } finally {
    if (cleanup2) await cleanup2()
    await cleanup1()
  }
}

async function testSingleChildGraceCatchesLateSibling() {
  const h = createHarness({
    options: { settleMs: 80, minChildren: 2 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("GRACE FINAL") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Grace window")
    const a = h.spawnChild(parent.id, "code-reviewer", "Task A")
    h.finishChild(a.id, "REPORT A GRACE")
    // After the first settle window, but inside the extra single-child grace.
    await sleep(100)
    const b = h.spawnChild(parent.id, "debugger", "Task B")
    h.finishChild(b.id, "REPORT B GRACE")
    await until(() => finalDeliveries(h, parent.id).length === 1, "final with late-registered sibling")
    const delivery = finalDeliveries(h, parent.id)[0]
    assert.match(delivery.text, /GRACE FINAL/)
    assert.match(delivery.text, /analyzed 2 subagent report\(s\)/)
    const prompts = h.managerPrompts().map((entry) => entry.text).join("\n")
    assert.match(prompts, /REPORT A GRACE/)
    assert.match(prompts, /REPORT B GRACE/)
    assert.equal(h.createdManagers.length, 1)
    console.log("PASS a sibling registering during the single-child grace window joins the batch instead of being skipped")
  } finally {
    await cleanup()
  }
}

async function testDoubleDashKeepsLiteralModelFlagInTask() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond }) => respond(finalMarkdown("Done")),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Escaping")
    await h.invokeTeamCommand(parent.id, "review login -- --model flash")
    const first = h.parentPrompts(parent.id)[0]
    assert.match(first.text, /for this task: review login --model flash/)
    assert.doesNotMatch(first.text, /Use model/)
    assert.equal(first.metadata.officeManager.model, null)

    const p2 = h.createParent("build", "Escaping with flag")
    await h.invokeTeamCommand(p2.id, "--model dataman fix parser -- --model flash")
    const second = h.parentPrompts(p2.id)[0]
    assert.match(second.text, /for this task: fix parser --model flash/)
    assert.match(second.text, /Use model `gateway\/qwen3\.8-27b`/)
    assert.equal(second.metadata.officeManager.model, "gateway/qwen3.8-27b")
    console.log("PASS `--` ends flag parsing so literal --model prose stays in the task text")
  } finally {
    await cleanup()
  }
}

async function testStaleDeletionRecoversRealReport() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("DELETED RECOVERY FINAL") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Stale deletion")
    const a = h.spawnChild(parent.id, "code-reviewer", "Code review")
    const b = h.spawnChild(parent.id, "debugger", "Debug task")
    // The child already wrote its real report, but the deletion event arrives
    // before any end event; the stale context still holds the message.
    h.finishChild(b.id, "REAL REPORT B BEFORE DELETE", "succeeded", { emit: false })
    h.finishChild(a.id, "Report A.")
    await until(() => h.managerPrompts().length === 1, "A progress prompt")
    h.deleteSession(b.id)
    await until(() => finalDeliveries(h, parent.id).length === 1, "final after deleted child")
    const finalPrompt = h.managerPrompts()[1].text
    assert.match(finalPrompt, /REAL REPORT B BEFORE DELETE/)
    assert.doesNotMatch(finalPrompt, /deleted before it submitted a report/)
    console.log("PASS deleting a child with stale context recovers its real report instead of a placeholder")
  } finally {
    await cleanup()
  }
}

async function testDuplicateEndEventDoesNotStallOrDuplicate() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("DUPLICATE END FINAL") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Duplicate end")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review A")
    const b = h.spawnChild(parent.id, "debugger", "Debug B")
    h.finishChild(a.id, "REPORT A DUP")
    // Real OpenCode emits one terminal event per busy period, and restarts can
    // replay them: push A's success event a second time.
    h.emitEnd(a.id, "succeeded")
    h.finishChild(b.id, "REPORT B DUP")
    await until(() => finalDeliveries(h, parent.id).length === 1, "final despite duplicate end event")
    const prompts = h.managerPrompts().map((entry) => entry.text).join("\n")
    // A's report may legitimately appear in more than two prompts (e.g. if it
    // arrives during B's final settle window), but it must never be processed
    // as a separate third report: no prompt may claim more reports exist.
    assert.doesNotMatch(prompts, /Report [3-9] of /, "duplicate end event must not create a phantom third report")
    assert.equal(finalDeliveries(h, parent.id).length, 1, "exactly one final delivery")
    console.log("PASS a replayed duplicate end event is ignored: no stall, no phantom report")
  } finally {
    await cleanup()
  }
}

async function testManagerInterruptedFallsBack() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) => {
      if (input.text.includes("Your previous reply was not a FINAL CONCLUSION")) {
        respond("   ")
        return
      }
      if (input.text.includes("FINAL REPORT RECEIVED")) {
        respond("   ")
        return
      }
      respond("Running analysis.")
    },
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Manager interrupted")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review A")
    const b = h.spawnChild(parent.id, "debugger", "Debug B")
    h.finishChild(a.id, "A INTERRUPT BODY")
    h.finishChild(b.id, "B INTERRUPT BODY")
    await until(() => finalDeliveries(h, parent.id, "fallback").length === 1, "fallback after manager interrupt")
    const fallback = finalDeliveries(h, parent.id, "fallback")[0]
    assert.match(fallback.text, /\[Office Manager - analysis unavailable\]/)
    assert.match(fallback.text, /A INTERRUPT BODY/)
    assert.equal(finalDeliveries(h, parent.id, "final").length, 0, "no final conclusion delivered")
    const prompts = h.managerPrompts().map((entry) => entry.text).join("\n")
    assert.match(prompts, /Your previous reply was not a FINAL CONCLUSION/, "one corrective re-ask was made")
    console.log("PASS a misfired Office Manager final ask is corrected once, then falls back to raw reports")
  } finally {
    await cleanup()
  }
}

async function testEmptyConclusionFallsBack() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) => {
      if (input.text.includes("FINAL REPORT RECEIVED")) {
        respond("   ")
      } else {
        respond("Running analysis.")
      }
    },
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Empty conclusion")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review A")
    const b = h.spawnChild(parent.id, "debugger", "Debug B")
    h.finishChild(a.id, "A EMPTY BODY")
    h.finishChild(b.id, "B EMPTY BODY")
    await until(() => finalDeliveries(h, parent.id, "fallback").length === 1, "fallback after empty conclusion")
    const fallback = finalDeliveries(h, parent.id, "fallback")[0]
    assert.match(fallback.text, /did not return a formatted FINAL CONCLUSION|empty or invalid conclusion/)
    assert.match(fallback.text, /A EMPTY BODY/)
    assert.equal(finalDeliveries(h, parent.id, "final").length, 0)
    console.log("PASS a blank FINAL CONCLUSION reply falls back to raw reports")
  } finally {
    await cleanup()
  }
}

async function testWatchedAgentsAllMode() {
  const h = createHarness({
    options: { settleMs: 25, watchedAgents: "*" },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("WILD FINAL") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Watch all")
    const x = h.spawnChild(parent.id, "custom-rogue-x", "Rogue X")
    const y = h.spawnChild(parent.id, "custom-rogue-y", "Rogue Y")
    h.finishChild(x.id, "ROGUE X REPORT")
    h.finishChild(y.id, "ROGUE Y REPORT")
    await until(() => finalDeliveries(h, parent.id).length === 1, "final for unlisted agents in * mode")
    const prompts = h.managerPrompts().map((entry) => entry.text).join("\n")
    assert.match(prompts, /ROGUE X REPORT/)
    assert.match(prompts, /ROGUE Y REPORT/)
    assert.equal(h.createdManagers.length, 1)
    console.log("PASS watchedAgents: * tracks non-default agents and still consolidates")
  } finally {
    await cleanup()
  }
}

async function testStatusNotifications() {
  const h = createHarness({
    options: { settleMs: 25 },
    managerBehavior: ({ respond, input }) =>
      respond(input.text.includes("FINAL REPORT RECEIVED") ? finalMarkdown("STATUS TEST FINAL") : "Running analysis."),
  })
  const cleanup = await h.start()
  try {
    const parent = h.createParent("build", "Status notifications")
    const a = h.spawnChild(parent.id, "code-reviewer", "Review A")
    const b = h.spawnChild(parent.id, "debugger", "Debug B")
    h.finishChild(a.id, "A STATUS REPORT")
    h.finishChild(b.id, "B STATUS REPORT")
    await until(() => finalDeliveries(h, parent.id).length === 1, "final after status notifications")

    // Collect all parent prompts and filter for status messages
    const statuses = h.parentPrompts(parent.id).filter((entry) => entry.metadata?.officeManager?.kind === "status")
    assert.equal(statuses.length, 2, "one status notification per report")

    // First status: 1/2, code-reviewer, 1 remaining
    assert.match(statuses[0].text, /1\/2 report/)
    assert.match(statuses[0].text, /code-reviewer/)
    assert.match(statuses[0].text, /1 subagent\(s\) still running/)
    assert.match(statuses[0].text, /Office Manager is analyzing/)

    // Second status: 2/2, debugger, 0 remaining
    assert.match(statuses[1].text, /2\/2 report/)
    assert.match(statuses[1].text, /debugger/)
    assert.match(statuses[1].text, /0 subagent\(s\) still running/)

    // Status messages must not interfere with the final delivery
    const final = finalDeliveries(h, parent.id)[0]
    assert.match(final.text, /STATUS TEST FINAL/)
    assert.equal(finalDeliveries(h, parent.id).length, 1, "exactly one final")

    // The status kind must be distinguishable from final and fallback
    for (const s of statuses) {
      assert.equal(s.metadata.officeManager.kind, "status")
      assert.ok(s.metadata.officeManager.done >= 1)
      assert.ok(s.metadata.officeManager.total >= 2)
      assert.ok(s.metadata.officeManager.remaining >= 0)
    }
    console.log("PASS status notifications show report count, manager activity, and remaining subagents")
  } finally {
    await cleanup()
  }
}

// ---------------------------------------------------------------------------
// Run all tests
// ---------------------------------------------------------------------------

await testTwoSubagentsIncremental()
await testSingleChildSkipped()
await testLateSiblingRevision()
await testManagerFailureFallback()
await testFailedChildPlaceholder()
await testDuplicateInstancesGuarded()
await testUnwatchedAndNestedIgnored()
await testParentDeletedClosesBatch()
await testTeamCommandModelOverride()
await testTeamCommandDefaultAndReset()
await testTeamCommandInvalidModel()
await testTeamCommandDisposedOnCleanup()
await testTeamCommandCustomAliases()
await testReloadMidBatchRecoversAndDelivers()
await testOfflineFinishedChildrenRecovered()
await testReloadDuringFinalReplyReasksManager()
await testPendingModelChoiceSurvivesRestart()
await testModelOverrideDoesNotLeakAcrossBatches()
await testOverlappingBatchSealsOldAndIsolatesModel()
await testFinalReplyValidationAndCorrection()
await testStoredConclusionRecoveryIsExactlyOnce()
await testLateReportSurvivesReload()
await testSingleChildGraceCatchesLateSibling()
await testDoubleDashKeepsLiteralModelFlagInTask()
await testStaleDeletionRecoversRealReport()
await testDuplicateEndEventDoesNotStallOrDuplicate()
await testManagerInterruptedFallsBack()
await testEmptyConclusionFallsBack()
await testWatchedAgentsAllMode()
await testStatusNotifications()
console.log("\nALL TESTS PASSED")
