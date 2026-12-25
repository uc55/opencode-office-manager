// Office Manager plugin for OpenCode V2.
//
// Watches subagent child sessions of a parent session. Each subagent's final
// report is forwarded to one dedicated Office Manager analyst session as soon
// as it finishes, so analysis happens incrementally in the background. Once
// the last subagent in the batch has reported, the manager's consolidated
// conclusion is delivered back to the parent session for the user.
//
// Active batches and pending --model choices are persisted so a plugin reload
// or server restart mid-batch resumes analysis instead of dropping it.

import { Plugin } from "@opencode/plugin"

const PLUGIN_ID = "office-manager"
const MANAGER_AGENT = "office-manager"

const DEFAULT_WATCHED_AGENTS = [
  "code-reviewer",
  "test-automator",
  "performance-engineer",
  "debugger",
  "architect-reviewer",
]

const DEFAULTS = {
  minChildren: 2,
  settleMs: 1_500,
  maxReportChars: 24_000,
  managerTimeoutMs: 15 * 60_000,
  recoveryTtlMs: 24 * 60 * 60_000,
}

const CHILD_END_EVENTS = new Set([
  "session.execution.succeeded",
  "session.execution.failed",
  "session.execution.interrupted",
])

const SUBSCRIBED_EVENTS = [
  "session.created",
  "session.execution.started",
  "session.execution.succeeded",
  "session.execution.failed",
  "session.execution.interrupted",
  "session.deleted",
]

const TEAM_COMMAND = "ag_team"
const TEAM_COMMAND_DESCRIPTION =
  "Run 2+ specialist subagents in parallel; Office Manager returns one conclusion. Option: --model <alias|provider/model>"
const PENDING_MODEL_TTL_MS = 15 * 60_000
const STATE_STORAGE_KEY = "office-manager.runtime-state"
const PENDING_STORAGE_KEY = "office-manager.pending-models"
const FALLBACK_MESSAGE_LIMIT = 160_000

// Short names accepted by /ag_team --model. Extend or override them with the
// "modelAliases" plugin option in opencode.json (null removes an alias).
const DEFAULT_MODEL_ALIASES = {
  flash: "opencode/deepseek-v4.1-flash-free",
  dataman: "gateway/qwen3.8-27b",
  think: "gateway/qwen3.8-27b-think",
}

// OpenCode loads one plugin instance per location, and every instance receives
// every session event. Only one runtime may handle events in this server
// process, so the newest instance claims this slot and stops all older ones
// (including concurrent hot-reload races).
const RUNTIME_REGISTRY = Symbol.for("opencode.office-manager.runtime")

export default Plugin.define({
  id: PLUGIN_ID,
  setup(ctx) {
    return setupOfficeManager(ctx, ctx.options ?? {})
  },
})

/**
 * @param {any} ctx OpenCode V2 plugin context
 * @param {Record<string, unknown>} rawOptions Options from opencode.json
 */
export async function setupOfficeManager(ctx, rawOptions = {}) {
  const options = normalizeOptions(rawOptions)
  const controller = new AbortController()
  const registry = sharedRegistry()

  /** @type {Map<string, any>} batchID -> live batch */
  const batches = new Map()
  /** @type {Map<string, any>} parentID -> batch currently accepting new children */
  const parentBatches = new Map()
  /** @type {Map<string, any>} child sessionID -> batch */
  const childToBatch = new Map()
  /** @type {Map<string, any>} child sessionID -> late report entry for a closed batch */
  const lateChildren = new Map()
  /** @type {Map<string, string>} every child sessionID -> its parentID */
  const allParents = new Map()
  /** @type {Set<string>} Office Manager session IDs created by this plugin */
  const managerIDs = new Set()
  /** @type {Map<string, any>} Office Manager sessionID -> batch */
  const managerToBatch = new Map()
  /** @type {Map<string, { settle: (result: { ok: boolean, text?: string, error?: string }) => void }>} */
  const managerWaiters = new Map()
  /** @type {Set<Promise<unknown>>} running processBatch tasks, awaited on unload */
  const batchTasks = new Set()

  let stopped = false
  let loop = Promise.resolve()
  let commandRegistration = null
  let stateReady = false
  let persistChain = Promise.resolve()

  const runtime = {
    stop: async () => {
      if (stopped) return
      // Signal unload first so in-flight batch work breaks out instead of
      // delivering stale conclusions or failure notices while we snapshot.
      stopped = true
      if (registry.current === runtime) registry.current = null
      controller.abort()
      for (const waiter of managerWaiters.values()) {
        waiter.settle({ ok: false, error: "Office Manager plugin unloaded" })
      }
      managerWaiters.clear()
      if (batchTasks.size > 0) {
        // Wait for in-flight batch work to settle before snapshotting. No
        // arbitrary cap: the old runtime is the authoritative writer until its
        // final persist lands, so a stale snapshot must not overwrite the new
        // runtime's fresher state. The epoch guard on restore is a safety net,
        // but letting the writes finish is the primary defense.
        await Promise.allSettled([...batchTasks])
      }

      // Save active batches before tearing anything down so a reload or restart
      // can resume them (the new runtime also reads the process-local handoff).
      let snapshot = null
      if (stateReady) {
        try {
          snapshot = serializeState()
          sharedRegistry().lastState = snapshot
        } catch (error) {
          warn("could not snapshot Office Manager state", error)
        }
        if (snapshot) await persistFinalState(snapshot)
        else if (storageAvailable()) await persistPendingModels(ctx.storage)
      }
      for (const batch of batches.values()) batch.closed = true
      batches.clear()
      parentBatches.clear()
      childToBatch.clear()
      lateChildren.clear()
      allParents.clear()
      managerIDs.clear()
      managerToBatch.clear()
      await loop.catch(() => {})
    },
  }

  // Claim the single event-runtime slot synchronously, before any await, so that
  // concurrent plugin loads collapse to the newest instance.
  const previous = registry.current
  registry.current = runtime
  if (previous && typeof previous.stop === "function") {
    try {
      await previous.stop()
    } catch {
      /* old runtime is already gone */
    }
  }

  // Register /ag_team in this plugin instance's location, so every workspace
  // gets the command even though only one instance handles session events.
  if (ctx?.command?.transform) {
    try {
      commandRegistration = await ctx.command.transform((editor) => {
        editor.add({
          name: TEAM_COMMAND,
          description: teamCommandDescription(options),
          execute: (input) => executeTeamCommand(input),
        })
      })
    } catch (error) {
      warn("could not register ag_team command", error)
    }
  }

  // ---------------------------------------------------------------------------
  // Event stream
  // ---------------------------------------------------------------------------

  // Only the newest runtime restores state and subscribes to events. An older
  // instance may already have been replaced while registering its command; it
  // still keeps the command registration for its own location.
  if (!stopped && registry.current === runtime) {
    const { restored, late } = await restoreState()
    if (!stopped && registry.current === runtime) {
      stateReady = true

      loop = (async () => {
        try {
          const events = ctx.event.subscribe({ types: SUBSCRIBED_EVENTS, signal: controller.signal })
          for await (const event of events) {
            if (stopped) break
            try {
              await handleEvent(event)
            } catch (error) {
              warn("event handler failed", error)
            }
          }
        } catch (error) {
          if (!stopped && !controller.signal.aborted) warn("event stream stopped", error)
        }
      })()

      if (restored.length > 0) {
        void recoverRestoredBatches(restored).catch((error) => warn("batch recovery failed", error))
      }
      if (late.length > 0) {
        void recoverLateChildren().catch((error) => warn("late report recovery failed", error))
      }
    }
  }

  return async () => {
    await runtime.stop()
    if (commandRegistration) {
      const registration = commandRegistration
      commandRegistration = null
      try {
        await registration.dispose?.()
      } catch (error) {
        warn("could not dispose ag_team command", error)
      }
    }
  }

  // ---------------------------------------------------------------------------
  // /ag_team command
  // ---------------------------------------------------------------------------

  async function executeTeamCommand(input) {
    const sessionID = input?.sessionID
    if (!sessionID) throw new Error("ag_team needs a session")
    const prompt = input?.prompt ?? {}
    const delivery = input?.delivery ?? "queue"
    const parsed = parseTeamCommand(prompt.text ?? "")

    let model = null
    if (parsed.modelSpec && parsed.modelSpec.toLowerCase() !== "default") {
      model = await resolveModel(ctx, parsed.modelSpec, options.modelAliases)
    }
    // Every /ag_team records a reservation, even without --model, so a new
    // command starts a fresh batch with its own model choice instead of
    // inheriting an earlier batch's override.
    setPendingManagerModel(sessionID, model)
    await persistPendingModels(ctx.storage)

    const metadata = {
      ...(prompt.metadata ?? {}),
      officeManager: { kind: "team-command", parentID: sessionID, model: model ? modelToString(model) : null },
    }
    await ctx.session.prompt({
      ...prompt,
      sessionID,
      text: buildTeamPrompt(parsed.task, model, options),
      delivery,
      metadata,
    })
  }

  // ---------------------------------------------------------------------------
  // Dispatch
  // ---------------------------------------------------------------------------

  async function handleEvent(event) {
    const type = event?.type
    const data = event?.data ?? {}

    if (type === "session.created") {
      onCreate(data)
      return
    }
    if (type === "session.execution.started") {
      onStarted(data)
      return
    }
    if (CHILD_END_EVENTS.has(type)) {
      await onEnd(type, data)
      return
    }
    if (type === "session.deleted") {
      await onDeleted(data)
    }
  }

  function onCreate(data) {
    const sessionID = data.sessionID
    const parentID = data.parentID
    if (!sessionID || !parentID) return

    allParents.set(sessionID, parentID)

    // Subagents spawned by subagents (or by the manager itself) are not part of
    // the parent's report batch.
    if (allParents.has(parentID)) return
    if (managerIDs.has(parentID)) return
    if (sessionID === MANAGER_AGENT || managerIDs.has(sessionID)) return

    const agent = typeof data.agent === "string" ? data.agent : ""
    if (!options.watchesAll && !options.watchedAgents.has(agent)) return
    if (agent === MANAGER_AGENT) return

    const reservation = peekPendingReservation(parentID)
    let batch = parentBatches.get(parentID)
    if (reservation && batch && !batch.closed) {
      // A newer /ag_team command is waiting for its own batch; finish the old
      // batch with the children it already has.
      batch.sealed = true
      if (parentBatches.get(parentID) === batch) parentBatches.delete(parentID)
      log(`batch ${batch.shortID}: sealed by a newer /ag_team command`)
      void persistState()
      batch = null
    }
    if (!batch || batch.closed) {
      batch = createBatch(parentID)
      if (reservation) {
        batch.modelOverride = claimPendingReservation(parentID).model
        void persistPendingModels(ctx.storage)
      }
      batches.set(batch.batchID, batch)
      parentBatches.set(parentID, batch)
      log(`batch ${batch.shortID}: opened for parent ${parentID}`)
    }

    batch.children.set(sessionID, {
      id: sessionID,
      parentID,
      agent,
      title: typeof data.title === "string" ? data.title : "",
      status: "created",
      reported: false,
      error: undefined,
      report: "",
    })
    batch.active.add(sessionID)
    childToBatch.set(sessionID, batch)
    log(`batch ${batch.shortID}: tracking ${agent} (${sessionID})`)
    void persistState()
  }

  function onStarted(data) {
    const sessionID = data.sessionID
    if (!sessionID) return
    const batch = childToBatch.get(sessionID)
    if (!batch || batch.closed) return
    const record = batch.children.get(sessionID)
    if (!record || record.reported) return
    record.status = "running"
    batch.active.add(sessionID)
  }

  async function onEnd(type, data) {
    const sessionID = data.sessionID
    if (!sessionID) return

    const waiter = managerWaiters.get(sessionID)
    if (waiter) {
      managerWaiters.delete(sessionID)
      if (type === "session.execution.succeeded") {
        settleManagerSuccess(sessionID, waiter)
      } else if (type === "session.execution.failed") {
        waiter.settle({
          ok: false,
          error: formatError(data.error) || "Office Manager execution failed",
        })
      } else {
        waiter.settle({ ok: false, error: `Office Manager was interrupted (${data.reason ?? "unknown"})` })
      }
      return
    }

    const batch = childToBatch.get(sessionID)
    if (batch && !batch.closed) {
      const record = batch.children.get(sessionID)
      if (!record || record.reported) return

      // Claim the report before any await so a duplicate or replayed end event
      // (real OpenCode emits one per busy period, and server restarts can
      // re-deliver terminal events) is ignored instead of being collected twice.
      record.reported = true
      batch.active.delete(sessionID)
      record.status =
        type === "session.execution.succeeded" ? "succeeded" : type === "session.execution.failed" ? "failed" : "interrupted"
      record.error = data.error
      // Persist the claim immediately so an unload mid-collect does not lose
      // the report from the snapshot. The text is still unknown; the new
      // runtime will re-collect from the child's outcome.
      void persistState()

      const draft = { ...record, status: record.status, error: data.error }
      const item = await collectReport(draft, type)
      if (batch.closed || stopped) {
        // Unload in flight: keep the report recoverable from the child's outcome.
        record.reported = false
        batch.active.add(sessionID)
        return
      }

      record.title = item.title
      record.report = item.text
      batch.queue.push(item)
      log(`batch ${batch.shortID}: received ${record.agent} report (${record.status})`)
      void persistState()
      // Notify the parent that a report landed and the manager is analyzing it.
      void deliverStatus(batch, item).catch((error) =>
        warn(`batch ${batch.shortID}: status delivery failed: ${describe(error)}`),
      )
      startBatchProcessing(batch)
      return
    }

    // A child that belonged to an already-closed batch still deserves a notice
    // instead of silently dropping its report.
    const late = lateChildren.get(sessionID)
    if (late) {
      const status =
        type === "session.execution.succeeded" ? "succeeded" : type === "session.execution.failed" ? "failed" : "interrupted"
      const record = {
        id: sessionID,
        parentID: late.parentID,
        agent: late.agent,
        title: late.title,
        status,
        error: data.error,
        report: "",
      }
      const item = await collectReport(record, type)
      // Remove from lateChildren only after the report is collected and
      // delivered. If either throws, the entry stays so a replayed end event
      // can retry instead of permanently losing the report.
      await deliverLateReport(late, item)
      lateChildren.delete(sessionID)
      void persistState()
    }
  }

  async function markDeletedChild(batch, record) {
    if (!batch || batch.closed || record.reported) return false
    let text = ""
    try {
      const messages = await ctx.session.context({ sessionID: record.id })
      text = extractLastAssistantText(messages).trim()
    } catch {
      /* session is already gone */
    }
    if (batch.closed || stopped || record.reported) return false
    record.reported = true
    record.status = "deleted"
    batch.active.delete(record.id)
    record.report = text
      ? `(The subagent session was deleted after writing this report; recovered from its last message.)\n\n${truncate(text, options.maxReportChars)}`
      : "(The subagent session was deleted before it submitted a report.)"
    batch.queue.push(reportItem(record))
    return true
  }

  async function onDeleted(data) {
    const sessionID = data.sessionID
    if (!sessionID) return

    const waiter = managerWaiters.get(sessionID)
    if (waiter) {
      managerWaiters.delete(sessionID)
      waiter.settle({ ok: false, error: "Office Manager session was deleted" })
    }

    const managerBatch = managerToBatch.get(sessionID)
    if (managerBatch) {
      managerToBatch.delete(sessionID)
      managerIDs.delete(sessionID)
      if (managerBatch.managerID === sessionID) {
        managerBatch.managerID = null
        managerBatch.managerCreating = null
      }
    }

    const batch = childToBatch.get(sessionID)
    if (batch && !batch.closed) {
      const record = batch.children.get(sessionID)
      if (record && (await markDeletedChild(batch, record))) {
        if (!stopped && !batch.closed) startBatchProcessing(batch)
      }
    }

    if (lateChildren.delete(sessionID)) void persistState()

    for (const parentBatch of [...batches.values()]) {
      if (parentBatch.parentID === sessionID) closeBatch(parentBatch, "parent session deleted", { parentGone: true })
    }
    for (const [childID, entry] of [...lateChildren]) {
      if (entry.parentID === sessionID) lateChildren.delete(childID)
    }

    allParents.delete(sessionID)
    childToBatch.delete(sessionID)
    void persistState()
  }

  // ---------------------------------------------------------------------------
  // Report collection
  // ---------------------------------------------------------------------------

  async function collectReport(record, endType) {
    try {
      const info = await ctx.session.get({ sessionID: record.id })
      if (info?.title) record.title = info.title
    } catch {
      /* title is optional */
    }

    let text = ""
    try {
      const messages = await ctx.session.context({ sessionID: record.id })
      text = extractLastAssistantText(messages)
    } catch (error) {
      warn(`could not read report from ${record.agent} (${record.id})`, error)
    }

    let body = text.trim()
    if (endType === "session.execution.failed") {
      const errorText = formatError(record.error) || "unknown error"
      body = `The subagent failed: ${errorText}` + (body ? `\n\nPartial output before failure:\n${body}` : "")
    } else if (endType === "session.execution.interrupted") {
      body = (body ? `${body}\n\n` : "") + "(The subagent was interrupted before finishing.)"
    } else if (!body) {
      body = "(The subagent finished without a text report.)"
    }

    record.report = truncate(body, options.maxReportChars)
    return reportItem(record)
  }

  // ---------------------------------------------------------------------------
  // Batch pipeline
  // ---------------------------------------------------------------------------

  function createBatch(parentID) {
    const batchID = crypto.randomUUID()
    return {
      batchID,
      shortID: batchID.slice(0, 8),
      parentID,
      managerID: null,
      managerCreating: null,
      modelOverride: null,
      sealed: false,
      children: new Map(),
      active: new Set(),
      queue: [],
      processed: new Set(),
      askedFinal: false,
      inFlight: null,
      conclusion: null,
      conclusionVersion: 0,
      processing: false,
      closed: false,
      createdAt: Date.now(),
    }
  }

  function startBatchProcessing(batch) {
    if (batch.processing || batch.closed || stopped) return Promise.resolve()
    let task
    task = processBatch(batch)
      .catch((error) => warn(`batch ${batch.shortID}: processBatch failed`, error))
      .finally(() => batchTasks.delete(task))
    batchTasks.add(task)
    return task
  }

  function reportItem(record) {
    return {
      childID: record.id,
      agent: record.agent,
      title: record.title || "(untitled)",
      status: record.status,
      text: record.report,
    }
  }

  function isFinalCandidate(batch, item) {
    if (batch.active.size > 0 || batch.queue.length > 0) return false
    for (const id of batch.children.keys()) {
      if (id !== item.childID && !batch.processed.has(id)) return false
    }
    return true
  }

  function hasPendingWork(batch, ignoreChildID = null) {
    if (batch.active.size > 0 || batch.queue.length > 0) return true
    for (const id of batch.children.keys()) {
      if (id !== ignoreChildID && !batch.processed.has(id)) return true
    }
    return false
  }

  async function processBatch(batch) {
    if (batch.processing) return
    batch.processing = true
    try {
      while (batch.queue.length > 0 && !batch.closed && !stopped) {
        const item = batch.queue.shift()
        batch.inFlight = item
        void persistState()

        // If this report could be the last one, give late siblings a brief
        // moment to register before declaring the batch complete.
        let final = isFinalCandidate(batch, item)
        if (final && options.settleMs > 0) {
          await sleep(options.settleMs, controller.signal)
          if (batch.closed || stopped) break
          final = isFinalCandidate(batch, item)
        }

        if (final && batch.children.size < options.minChildren) {
          // A single-subagent batch gets one extra grace window for a sibling
          // from the same parallel spawn to appear before being skipped.
          if (options.settleMs > 0) {
            await sleep(options.settleMs, controller.signal)
            if (batch.closed || stopped) break
            if (batch.children.size > 1 || hasPendingWork(batch, item.childID)) {
              final = isFinalCandidate(batch, item)
            }
          }
          if (batch.children.size < options.minChildren) {
            batch.inFlight = null
            closeBatch(batch, `only ${batch.children.size} subagent(s); Office Manager not needed`)
            break
          }
        }
        if (stopped || batch.closed) break

        const managerID = await ensureManager(batch)
        if (!managerID) throw new Error("Office Manager session could not be created")
        if (stopped || batch.closed) break

        // A sibling may also have registered while the manager session was created.
        if (final && !isFinalCandidate(batch, item)) final = false

        const revised = final && batch.askedFinal
        const promptText = final
          ? buildFinalPrompt(batch, item, revised)
          : buildProgressPrompt(batch, item)
        if (final) batch.askedFinal = true
        void persistState()

        let reply = await askManager(batch, promptText)
        if (stopped || batch.closed) break

        // A final reply must actually be a final conclusion, not a running
        // analysis. Re-ask once; if it still is not, fall back to raw reports.
        if (final && reply.ok && !isFinalConclusion(reply.text)) {
          warn(`batch ${batch.shortID}: Office Manager replied without a FINAL CONCLUSION; re-asking once`)
          reply = await askManager(batch, buildFinalCorrectionPrompt())
          if (stopped || batch.closed) break
          if (reply.ok && !isFinalConclusion(reply.text)) {
            reply = {
              ok: false,
              error: "Office Manager did not return a formatted FINAL CONCLUSION after re-asking",
            }
          }
        }

        if (!reply.ok) {
          warn(`batch ${batch.shortID}: Office Manager reply failed: ${reply.error}`)
          if (final) {
            if (stopped || batch.closed) break
            batch.processed.add(item.childID)
            await deliverFailure(batch, reply.error || "Office Manager did not reply")
            batch.inFlight = null
            closeBatch(batch, "analysis failed; fallback delivered")
            break
          }
          // A failed progress ask is not fatal: the next report gets a fresh ask.
          batch.processed.add(item.childID)
          batch.inFlight = null
          void persistState()
          continue
        }

        if (!final) {
          batch.processed.add(item.childID)
          batch.inFlight = null
          void persistState()
          continue
        }

        batch.processed.add(item.childID)
        batch.inFlight = null

        // A new subagent may have appeared while the manager was thinking.
        // Keep its analysis and wait for that report; a revised conclusion will
        // be requested once the newcomer finishes.
        if (hasPendingWork(batch, item.childID)) {
          void persistState()
          continue
        }
        if (stopped || batch.closed) break

        const conclusion = (reply.text || "").trim()
        if (!conclusion || !isFinalConclusion(conclusion)) {
          await deliverFailure(batch, "Office Manager returned an empty or invalid conclusion")
          closeBatch(batch, "analysis failed; fallback delivered")
          break
        }

        // Record the conclusion before delivering it. A reload either finds it
        // already in the parent or delivers this stored text without re-asking
        // the analyst; a version in the metadata makes delivery idempotent.
        const version = (batch.conclusionVersion ?? 0) + 1
        batch.conclusionVersion = version
        batch.conclusion = { version, childID: item.childID, text: conclusion, delivered: false }
        await persistState()
        if (stopped || batch.closed) break

        if (!(await deliverStoredConclusion(batch))) break
        batch.conclusion = { ...batch.conclusion, delivered: true }
        await persistState()
        if (stopped || batch.closed) break

        if (hasPendingWork(batch)) {
          log(`batch ${batch.shortID}: more reports pending after conclusion v${version}; continuing`)
          continue
        }
        closeBatch(batch, "final conclusion delivered")
      }
    } catch (error) {
      warn(`batch ${batch.shortID}: processing failed`, error)
      batch.inFlight = null
      if (!batch.closed && !stopped) {
        try {
          await deliverFailure(batch, describe(error))
        } catch (deliveryError) {
          warn(`batch ${batch.shortID}: failure notice could not be delivered`, deliveryError)
        }
        if (!batch.closed && !stopped) closeBatch(batch, "processing failed; fallback delivered")
      }
    } finally {
      batch.processing = false
    }
  }

  function closeBatch(batch, reason, { parentGone = false } = {}) {
    if (batch.closed) return
    batch.closed = true
    batch.inFlight = null
    batches.delete(batch.batchID)
    if (parentBatches.get(batch.parentID) === batch) parentBatches.delete(batch.parentID)
    for (const record of batch.children.values()) {
      childToBatch.delete(record.id)
      if (!parentGone && !record.reported) {
        // Keep watching unreported children so their report is delivered as a
        // late notice rather than silently dropped.
        lateChildren.set(record.id, {
          childID: record.id,
          parentID: batch.parentID,
          agent: record.agent,
          title: record.title || "",
          batchID: batch.batchID,
          shortID: batch.shortID,
          reason,
          createdAt: Date.now(),
        })
        allParents.set(record.id, batch.parentID)
      }
    }
    if (batch.managerID) {
      managerToBatch.delete(batch.managerID)
      const waiter = managerWaiters.get(batch.managerID)
      if (waiter) {
        managerWaiters.delete(batch.managerID)
        waiter.settle({ ok: false, error: `batch closed (${reason})` })
      }
    }
    void persistState()
    log(`batch ${batch.shortID}: closed (${reason})`)
  }

  // ---------------------------------------------------------------------------
  // Office Manager session
  // ---------------------------------------------------------------------------

  async function ensureManager(batch) {
    if (batch.managerID && managerIDs.has(batch.managerID)) return batch.managerID
    if (batch.managerCreating) return batch.managerCreating

    batch.managerCreating = (async () => {
      const parent = await safeGet(batch.parentID)
      const input = {
        title: `Office Manager - ${truncate(parent?.title?.trim() || "subagent batch", 60)}`,
        agent: MANAGER_AGENT,
        metadata: { officeManager: { role: "manager", batch: batch.batchID, parentID: batch.parentID } },
        permissions: [{ action: "*", resource: "*", effect: "deny" }],
      }
      if (parent?.location?.directory) input.location = { directory: parent.location.directory }
      const override = batch.modelOverride
      const model = override ?? (parent?.model?.id && parent?.model?.providerID ? pickModelRef(parent.model) : null)
      if (model) input.model = model

      const created = await ctx.session.create(input)
      batch.managerID = created.id
      managerIDs.add(created.id)
      managerToBatch.set(created.id, batch)
      void persistState()
      log(
        `batch ${batch.shortID}: Office Manager session ${created.id} ready` +
          (model ? ` (model ${modelToString(model)}${override ? ", /ag_team override" : ""})` : ""),
      )
      return created.id
    })().catch((error) => {
      batch.managerCreating = null
      batchTasks.delete(batch.managerCreating)
      throw error
    })

    batchTasks.add(batch.managerCreating)
    return batch.managerCreating
  }

  function askManager(batch, text) {
    return new Promise((resolve) => {
      const managerID = batch.managerID
      if (!managerID) {
        resolve({ ok: false, error: "Office Manager session is missing" })
        return
      }

      let settled = false
      const timer = setTimeout(() => {
        settle({ ok: false, error: `Timed out waiting for Office Manager after ${Math.round(options.managerTimeoutMs / 1000)}s` })
      }, options.managerTimeoutMs)
      timer.unref?.()

      const settle = (result) => {
        if (settled) return
        settled = true
        clearTimeout(timer)
        if (managerWaiters.get(managerID) === waiter) managerWaiters.delete(managerID)
        resolve(result)
      }
      const waiter = { settle }
      managerWaiters.set(managerID, waiter)

      Promise.resolve()
        .then(() =>
          ctx.session.prompt({
            sessionID: managerID,
            text,
            delivery: "queue",
            metadata: { officeManager: { kind: "report", batch: batch.batchID } },
          }),
        )
        .catch((error) => settle({ ok: false, error: `Could not message Office Manager: ${describe(error)}` }))
    })
  }

  async function settleManagerSuccess(sessionID, waiter) {
    try {
      const text = (await readManagerReply(sessionID)).trim()
      // A "successful" turn that produced no assistant text (e.g. the model
      // refused or the provider returned an empty completion) is a failure, not
      // a valid reply: let the batch fall back to raw reports.
      if (!text) {
        waiter.settle({ ok: false, error: "Office Manager returned an empty reply" })
        return
      }
      waiter.settle({ ok: true, text })
    } catch (error) {
      waiter.settle({ ok: false, error: `Could not read Office Manager reply: ${describe(error)}` })
    }
  }

  async function readManagerReply(sessionID) {
    for (let attempt = 0; attempt < 3; attempt += 1) {
      const messages = await ctx.session.context({ sessionID })
      const text = extractLastAssistantText(messages)
      if (text) return text
      if (stopped) return ""
      if (attempt < 2) await sleep(200)
    }
    return ""
  }

  // ---------------------------------------------------------------------------
  // Prompts and delivery
  // ---------------------------------------------------------------------------

  function buildProgressPrompt(batch, item) {
    const total = batch.children.size
    const index = Math.min(batch.processed.size + 1, total)
    const lines = []
    if (batch.processed.size === 0) {
      lines.push(
        "OFFICE MANAGER BRIEFING",
        "",
        `A batch of ${total} subagent report(s) is coming in from the team lead's session. ` +
          `${batch.active.size} subagent(s) are still running and ${batch.queue.length} finished report(s) are waiting behind this one. This first message includes the briefing and the first report together.`,
        "Follow your Office Manager instructions: analyze each report incrementally as it arrives. " +
          "Produce the FINAL CONCLUSION only when a message states that it contains the final report for this batch.",
        "",
      )
    }
    lines.push(
      "=== RUNNING UPDATE - NOT THE FINAL REPORT YET ===",
      `Report ${index} of ${total} known subagent(s). Still pending: ${batch.active.size} running, ${batch.queue.length} queued.`,
      `Subagent: ${item.agent}`,
      `Task: ${item.title}`,
      `Outcome: ${item.status}`,
      "",
      "REPORT START",
      item.text,
      "REPORT END",
      "",
      "Reply with a concise RUNNING ANALYSIS only: new findings and severity, how they agree or conflict with earlier reports, and open questions. Do NOT write the final conclusion yet.",
    )
    return lines.join("\n")
  }

  function buildFinalPrompt(batch, item, revised) {
    const total = batch.children.size
    const index = Math.min(batch.processed.size + 1, total)
    const lines = [
      "=== FINAL REPORT RECEIVED - NO OTHER KNOWN REPORT IS PENDING ===",
      `Report ${index} of ${total} known subagent(s). No other known subagent is currently running or queued. Treat this as the last expected report for this batch as currently known; if another report arrives later, you will be asked for an updated conclusion that supersedes this one.`,
      `Subagent: ${item.agent}`,
      `Task: ${item.title}`,
      `Outcome: ${item.status}`,
      "",
      "REPORT START",
      item.text,
      "REPORT END",
      "",
    ]
    if (revised) {
      lines.push(
        "This report arrived after your previous conclusion, so your earlier final conclusion is outdated. " +
          "Integrate this report with all earlier reports and write a complete updated FINAL CONCLUSION for the team lead now. It must replace the earlier conclusion.",
      )
    } else {
      lines.push("Synthesize every report in this batch and write the FINAL CONCLUSION for the team lead now.")
    }
    lines.push(
      "Output only the final conclusion in Markdown, starting with `# FINAL CONCLUSION` and including the required sections: Executive summary; Key findings (prioritized, citing subagent names and file/line references where available); Conflicts and gaps; Risks; Recommended next actions. Do not include meta commentary.",
    )
    return lines.join("\n")
  }

  function buildFinalCorrectionPrompt() {
    return [
      "Your previous reply was not a FINAL CONCLUSION.",
      "All known reports for this batch have arrived. Write the FINAL CONCLUSION for the team lead now.",
      "Output only the final conclusion in Markdown, starting with `# FINAL CONCLUSION` and including the required sections: Executive summary; Key findings (prioritized, citing subagent names and file/line references where available); Conflicts and gaps; Risks; Recommended next actions. Do not include meta commentary.",
    ].join("\n")
  }

  async function parentHasDelivery(batch, conclusion) {
    let messages
    try {
      messages = await ctx.session.context({ sessionID: batch.parentID })
    } catch {
      return false
    }
    if (!Array.isArray(messages)) return false
    return messages.some((message) => {
      if (!message || message.type !== "user") return false
      const marker = message?.metadata?.officeManager
      if (marker?.batch === batch.batchID && marker?.kind === "final" && marker?.version === conclusion.version) {
        return true
      }
      const text =
        typeof message?.text === "string"
          ? message.text
          : Array.isArray(message?.content)
            ? message.content
                .filter((part) => part && part.type === "text" && typeof part.text === "string")
                .map((part) => part.text)
                .join("\n")
            : ""
      return (
        text.includes("[Office Manager - final conclusion]") &&
        text.includes(batch.batchID) &&
        text.includes(`conclusion v${conclusion.version})`)
      )
    })
  }

  async function deliverStatus(batch, item) {
    const total = batch.children.size
    // Count every child that is not still actively running (includes the
    // report just collected plus any that finished earlier and are queued
    // or already processed).
    const done = total - batch.active.size
    const remaining = batch.active.size
    const parts = [
      "[Office Manager - status]",
      "",
      `${done}/${total} report(s) in (${item.agent} just finished). Office Manager is analyzing. ${remaining} subagent(s) still running.`,
    ]
    if (batch.managerID) {
      parts.push(`(The Office Manager analyst is active on this batch.)`)
    }
    parts.push(
      "",
      "---",
      `(Automated status from the Office Manager plugin. Do not analyze or summarize — just acknowledge if you wish. The final conclusion arrives after all known subagents finish.)`,
    )
    await ctx.session.prompt({
      sessionID: batch.parentID,
      text: parts.join("\n"),
      delivery: "queue",
      metadata: {
        officeManager: {
          kind: "status",
          batch: batch.batchID,
          done,
          total,
          remaining,
          agent: item.agent,
        },
      },
    })
  }

  async function deliverStoredConclusion(batch) {
    const conclusion = batch.conclusion
    if (!conclusion || !conclusion.text) return false
    if (conclusion.delivered) return true
    if (await parentHasDelivery(batch, conclusion)) {
      log(`batch ${batch.shortID}: conclusion v${conclusion.version} already reached the parent; skipping delivery`)
      batch.conclusion = { ...conclusion, delivered: true }
      return true
    }
    if (stopped || batch.closed) return false
    await deliverConclusion(batch, conclusion)
    return true
  }

  async function deliverConclusion(batch, conclusion) {
    const version = conclusion.version ?? 1
    const lines = ["[Office Manager - final conclusion]", ""]
    if (version > 1) {
      lines.push(`(Updated conclusion for batch ${batch.shortID}; supersedes the earlier final conclusion for this batch.)`, "")
    }
    lines.push(
      conclusion.text,
      "",
      "---",
      `(Automated message from the Office Manager plugin. It analyzed ${batch.processed.size} subagent report(s) for batch ${batch.batchID} (conclusion v${version}). Present this consolidated conclusion to the user as the final result for this batch. Do not call tools or re-run subagents unless the user asks.)`,
    )
    await ctx.session.prompt({
      sessionID: batch.parentID,
      text: lines.join("\n"),
      delivery: "queue",
      metadata: {
        officeManager: {
          kind: "final",
          batch: batch.batchID,
          version,
          childID: conclusion.childID,
          reports: batch.processed.size,
          supersedes: version > 1 ? version - 1 : undefined,
        },
      },
    })
    log(`batch ${batch.shortID}: delivered final conclusion v${version} (${batch.processed.size} report(s))`)
  }

  async function deliverFailure(batch, reason) {
    const parts = [
      "[Office Manager - analysis unavailable]",
      "",
      `The Office Manager could not produce a consolidated conclusion: ${truncate(reason || "unknown error", 500)}`,
      "",
      "Raw subagent reports collected so far:",
    ]
    for (const record of batch.children.values()) {
      parts.push(
        "",
        `### ${record.agent} - ${record.title || "(untitled)"} [${record.status || "pending"}]`,
        "",
        record.report || "(no report captured)",
      )
    }
    parts.push(
      "",
      "---",
      `(Automated fallback from the Office Manager plugin after ${batch.processed.size} of ${batch.children.size} report(s), for batch ${batch.batchID}. Present this to the user; do not call tools unless the user asks.)`,
    )
    await ctx.session.prompt({
      sessionID: batch.parentID,
      text: truncate(parts.join("\n"), FALLBACK_MESSAGE_LIMIT),
      delivery: "queue",
      metadata: { officeManager: { kind: "fallback", batch: batch.batchID } },
    })
    log(`batch ${batch.shortID}: delivered fallback notice`)
  }

  async function deliverLateReport(late, item) {
    const parent = await safeGet(late.parentID)
    if (!parent) return
    const parts = [
      "[Office Manager - late subagent report]",
      "",
      `${item.agent} (${item.title}) finished after its batch ${late.shortID} closed (${late.reason}). This report was not included in a consolidated conclusion:`,
      "",
      "REPORT START",
      item.text,
      "REPORT END",
      "",
      "---",
      `(Automated message from the Office Manager plugin for batch ${late.batchID}. Present this report to the user; do not call tools unless the user asks.)`,
    ]
    try {
      await ctx.session.prompt({
        sessionID: late.parentID,
        text: truncate(parts.join("\n"), FALLBACK_MESSAGE_LIMIT),
        delivery: "queue",
        metadata: { officeManager: { kind: "late-report", batch: late.batchID, childID: late.childID } },
      })
      log(`batch ${late.shortID}: delivered late ${item.agent} report (${item.status})`)
    } catch (error) {
      warn(`batch ${late.shortID}: could not deliver late ${item.agent} report`, error)
    }
  }

  // ---------------------------------------------------------------------------
  // Context helpers
  // ---------------------------------------------------------------------------

  async function safeGet(sessionID) {
    try {
      return await ctx.session.get({ sessionID })
    } catch {
      return null
    }
  }

  // ---------------------------------------------------------------------------
  // Durable state (survives plugin reloads and server restarts)
  // ---------------------------------------------------------------------------

  function normalizeModelChoice(raw) {
    if (!raw || typeof raw !== "object") return null
    if (typeof raw.providerID !== "string" || typeof raw.id !== "string") return null
    const ref = { providerID: raw.providerID, id: raw.id }
    if (typeof raw.variant === "string" && raw.variant) ref.variant = raw.variant
    return ref
  }

  function normalizeConclusion(raw) {
    if (!raw || typeof raw !== "object") return null
    if (typeof raw.text !== "string" || !raw.text.trim()) return null
    const version = Number.isFinite(raw.version) && raw.version > 0 ? Math.floor(raw.version) : 1
    return {
      version,
      childID: typeof raw.childID === "string" ? raw.childID : null,
      text: raw.text,
      delivered: !!raw.delivered,
    }
  }

  function stateIsEmpty(snapshot) {
    return (
      !snapshot ||
      ((Array.isArray(snapshot.batches) ? snapshot.batches.length : 0) === 0 &&
        (Array.isArray(snapshot.lateChildren) ? snapshot.lateChildren.length : 0) === 0)
    )
  }

  function serializeState() {
    const batchList = []
    for (const batch of batches.values()) {
      if (batch.closed) continue
      batchList.push({
        batchID: batch.batchID,
        parentID: batch.parentID,
        managerID: batch.managerID ?? null,
        modelOverride: batch.modelOverride ?? null,
        sealed: !!batch.sealed,
        createdAt: batch.createdAt,
        askedFinal: !!batch.askedFinal,
        inFlight: batch.inFlight ? { ...batch.inFlight } : null,
        conclusion: batch.conclusion ? { ...batch.conclusion } : null,
        conclusionVersion: batch.conclusionVersion ?? 0,
        children: [...batch.children.values()].map((record) => ({
          id: record.id,
          parentID: record.parentID,
          agent: record.agent,
          title: record.title ?? "",
          status: record.status ?? "created",
          reported: !!record.reported,
          error: record.error ?? null,
          report: record.report ?? "",
        })),
        active: [...batch.active],
        queue: batch.queue.map((item) => ({ ...item })),
        processed: [...batch.processed],
      })
    }
    const late = [...lateChildren.values()].map((entry) => ({ ...entry }))
    const reg = sharedRegistry()
    return { version: 2, savedAt: Date.now(), epoch: ++reg.epoch, batches: batchList, lateChildren: late }
  }

  function storageAvailable() {
    return !!(ctx?.storage && typeof ctx.storage.get === "function" && typeof ctx.storage.set === "function")
  }

  // Serializes writes so an older snapshot can never overwrite a newer one.
  function persistState() {
    if (!stateReady || !storageAvailable()) return persistChain
    let snapshot
    try {
      snapshot = serializeState()
    } catch (error) {
      warn("could not serialize Office Manager state", error)
      return persistChain
    }
    const storage = ctx.storage
    persistChain = persistChain
      .then(async () => {
        // Write-side epoch guard: if a newer runtime has already written a
        // higher-epoch snapshot (or removed the key), do not clobber it.
        const current = await storage.get(STATE_STORAGE_KEY)
        if (stateIsEmpty(snapshot) && typeof storage.remove === "function") {
          if (current && (current.epoch ?? 0) > snapshot.epoch) return
          await storage.remove(STATE_STORAGE_KEY)
        } else {
          if (current && (current.epoch ?? 0) > snapshot.epoch) return
          await storage.set(STATE_STORAGE_KEY, snapshot)
        }
      })
      .catch((error) => {
        warn("could not save Office Manager state", error)
      })
    return persistChain
  }

  async function persistFinalState(snapshot) {
    await persistChain.catch(() => {})
    const storage = ctx?.storage
    if (storageAvailable()) {
      try {
        // Write-side epoch guard: the old runtime is the authoritative writer
        // during the stop window, but a concurrent new runtime (started by a
        // double hot-reload) may have already written a higher-epoch snapshot.
        const current = await storage.get(STATE_STORAGE_KEY)
        if (current && (current.epoch ?? 0) > snapshot.epoch) {
          warn(`stale final persist skipped (stored epoch ${current.epoch} > ${snapshot.epoch})`)
        } else if (stateIsEmpty(snapshot)) {
          if (typeof storage.remove === "function") await storage.remove(STATE_STORAGE_KEY)
        } else {
          await storage.set(STATE_STORAGE_KEY, snapshot)
        }
      } catch (error) {
        warn("could not save Office Manager state before unload", error)
      }
      await persistPendingModels(storage)
    }
  }

  async function restoreState() {
    let saved = null
    if (storageAvailable()) {
      try {
        saved = await ctx.storage.get(STATE_STORAGE_KEY)
      } catch (error) {
        warn("could not load Office Manager state", error)
      }
    }
    // A reload in the same process also leaves the last snapshot in memory,
    // which works even if durable storage is unavailable or scoped per location.
    const handoff = sharedRegistry().lastState
    sharedRegistry().lastState = null
    if (handoff && typeof handoff === "object") {
      // Prefer the snapshot with the higher epoch (newer runtime generation).
      // Falls back to savedAt when epochs are equal or missing (legacy).
      if (!saved || (handoff.epoch ?? 0) > (saved.epoch ?? 0) || ((handoff.epoch ?? 0) === (saved.epoch ?? 0) && (handoff.savedAt ?? 0) > (saved.savedAt ?? 0))) {
        saved = handoff
      }
    }

    // Initialize the shared registry epoch from the restored snapshot so the
    // new runtime's first write is strictly higher than the old runtime's
    // last write. Without this, the epoch resets to 0 and the write-side
    // guard would reject every write from the new runtime.
    const reg = sharedRegistry()
    if (saved && typeof saved.epoch === "number" && saved.epoch > reg.epoch) {
      reg.epoch = saved.epoch
    }

    if (storageAvailable()) {
      try {
        const savedPending = await ctx.storage.get(PENDING_STORAGE_KEY)
        if (savedPending && Array.isArray(savedPending.models)) {
          const now = Date.now()
          const pending = sharedRegistry().pendingManagerModels
          for (const entry of savedPending.models) {
            if (!entry || typeof entry.parentID !== "string") continue
            if (!(entry.expiresAt > now)) continue
            const model = entry.model === null ? null : normalizeModelChoice(entry.model)
            if (entry.model !== null && !model) continue
            const current = pending.get(entry.parentID)
            if (!current || current.expiresAt < entry.expiresAt) {
              pending.set(entry.parentID, { model, expiresAt: entry.expiresAt })
            }
          }
        }
      } catch (error) {
        warn("could not load pending model choices", error)
      }
    }

    const restored = []
    const lateRestored = []
    const now = Date.now()
    if (!saved || typeof saved !== "object") return { restored, late: lateRestored }

    // Late reports belong to batches that already closed. They are restored
    // even when no live batch remains in the snapshot.
    for (const raw of Array.isArray(saved.lateChildren) ? saved.lateChildren : []) {
      if (!raw || typeof raw.childID !== "string" || typeof raw.parentID !== "string") continue
      if (typeof raw.createdAt === "number" && now - raw.createdAt > options.recoveryTtlMs) continue
      if (lateChildren.has(raw.childID)) continue
      const entry = {
        childID: raw.childID,
        parentID: raw.parentID,
        agent: typeof raw.agent === "string" ? raw.agent : "",
        title: typeof raw.title === "string" ? raw.title : "",
        batchID: typeof raw.batchID === "string" ? raw.batchID : "",
        shortID:
          typeof raw.shortID === "string"
            ? raw.shortID
            : typeof raw.batchID === "string"
              ? raw.batchID.slice(0, 8)
              : "",
        reason: typeof raw.reason === "string" ? raw.reason : "batch closed",
        createdAt: typeof raw.createdAt === "number" ? raw.createdAt : now,
      }
      lateChildren.set(entry.childID, entry)
      allParents.set(entry.childID, entry.parentID)
      lateRestored.push(entry)
    }

    if (!Array.isArray(saved.batches)) return { restored, late: lateRestored }
    for (const data of saved.batches) {
      if (!data || typeof data.batchID !== "string" || typeof data.parentID !== "string") continue
      if (typeof data.createdAt === "number" && now - data.createdAt > options.recoveryTtlMs) continue
      if (batches.has(data.batchID)) continue
      const children = new Map()
      for (const raw of Array.isArray(data.children) ? data.children : []) {
        if (!raw || typeof raw.id !== "string") continue
        children.set(raw.id, {
          id: raw.id,
          parentID: typeof raw.parentID === "string" ? raw.parentID : data.parentID,
          agent: typeof raw.agent === "string" ? raw.agent : "",
          title: typeof raw.title === "string" ? raw.title : "",
          status: typeof raw.status === "string" ? raw.status : "created",
          reported: !!raw.reported,
          error: raw.error ?? undefined,
          report: typeof raw.report === "string" ? raw.report : "",
        })
      }
      if (children.size === 0) continue

      const conclusion = normalizeConclusion(data.conclusion)
      const batch = {
        batchID: data.batchID,
        shortID: data.batchID.slice(0, 8),
        parentID: data.parentID,
        managerID: typeof data.managerID === "string" ? data.managerID : null,
        managerCreating: null,
        modelOverride: normalizeModelChoice(data.modelOverride),
        sealed: !!data.sealed,
        children,
        active: new Set(),
        queue: [],
        processed: new Set(Array.isArray(data.processed) ? data.processed : []),
        askedFinal: !!data.askedFinal,
        inFlight: null,
        conclusion,
        conclusionVersion:
          typeof data.conclusionVersion === "number" ? data.conclusionVersion : conclusion ? conclusion.version : 0,
        processing: false,
        closed: false,
        createdAt: typeof data.createdAt === "number" ? data.createdAt : now,
      }

      const queued = new Set()
      for (const raw of Array.isArray(data.queue) ? data.queue : []) {
        if (!raw || typeof raw.childID !== "string") continue
        batch.queue.push({ ...raw })
        queued.add(raw.childID)
      }
      // A report that was waiting for the manager when the runtime stopped goes
      // back to the front of the queue so it is analyzed by the next runtime.
      // If a conclusion is already stored but not delivered, recovery delivers
      // that stored text instead of re-asking the analyst.
      const pendingConclusion = batch.conclusion && !batch.conclusion.delivered
      const inFlight = data.inFlight && typeof data.inFlight.childID === "string" ? { ...data.inFlight } : null
      if (inFlight && !pendingConclusion && !queued.has(inFlight.childID)) {
        batch.queue.unshift(inFlight)
        queued.add(inFlight.childID)
      }
      // Safety net: never lose a collected report that had not been processed.
      for (const record of children.values()) {
        if (!record.reported) {
          batch.active.add(record.id)
        } else if (!batch.processed.has(record.id) && !queued.has(record.id)) {
          batch.queue.push(reportItem(record))
          queued.add(record.id)
        }
        childToBatch.set(record.id, batch)
        allParents.set(record.id, batch.parentID)
      }
      if (batch.managerID) {
        managerIDs.add(batch.managerID)
        managerToBatch.set(batch.managerID, batch)
      }
      batches.set(batch.batchID, batch)
      if (!batch.sealed) {
        const current = parentBatches.get(batch.parentID)
        if (!current || batch.createdAt >= current.createdAt) parentBatches.set(batch.parentID, batch)
      }
      restored.push(batch)
      log(`batch ${batch.shortID}: restored after reload for parent ${batch.parentID}`)
    }
    return { restored, late: lateRestored }
  }

  async function recoverRestoredBatches(restored) {
    for (const batch of restored) {
      if (stopped || batch.closed) return
      try {
        await recoverBatch(batch)
      } catch (error) {
        warn(`batch ${batch.shortID}: recovery failed`, error)
        if (!batch.closed && !stopped) {
          try {
            await deliverFailure(batch, `Could not recover batch after reload: ${describe(error)}`)
          } catch {
            /* parent may be gone */
          }
          if (!batch.closed && !stopped) closeBatch(batch, "recovery failed; fallback delivered")
        }
      }
    }
  }

  async function recoverLateChildren() {
    for (const late of [...lateChildren.values()]) {
      if (stopped || !lateChildren.has(late.childID)) continue
      const parent = await safeGet(late.parentID)
      if (!parent) {
        lateChildren.delete(late.childID)
        void persistState()
        continue
      }
      const info = await safeGet(late.childID)
      if (!info) {
        lateChildren.delete(late.childID)
        void persistState()
        continue
      }
      const outcome = typeof info.outcome === "string" ? info.outcome : ""
      if (outcome !== "succeeded" && outcome !== "failed" && outcome !== "interrupted") continue
      const type =
        outcome === "succeeded"
          ? "session.execution.succeeded"
          : outcome === "failed"
            ? "session.execution.failed"
            : "session.execution.interrupted"
      const record = {
        id: late.childID,
        parentID: late.parentID,
        agent: late.agent,
        title: typeof info.title === "string" && info.title ? info.title : late.title,
        status: outcome,
        error: undefined,
        report: "",
      }
      const item = await collectReport(record, type)
      // Delete only after delivery succeeds, matching the event-path pattern.
      // If either throws, the entry stays so a later recovery pass can retry.
      await deliverLateReport(late, item)
      lateChildren.delete(late.childID)
      void persistState()
    }
  }

  async function recoverBatch(batch) {
    if (stopped || batch.closed) return
    const parent = await safeGet(batch.parentID)
    if (stopped || batch.closed) return
    if (!parent) {
      closeBatch(batch, "parent session deleted", { parentGone: true })
      return
    }
    if (batch.managerID) {
      const manager = await safeGet(batch.managerID)
      if (stopped || batch.closed) return
      if (!manager) {
        managerIDs.delete(batch.managerID)
        managerToBatch.delete(batch.managerID)
        batch.managerID = null
        log(`batch ${batch.shortID}: previous Office Manager session is gone; a new one will be created`)
      }
    }

    // Catch up on children that started or finished while the runtime was
    // reloading: the session record keeps their terminal outcome.
    for (const record of [...batch.children.values()]) {
      if (stopped || batch.closed) return
      if (record.reported) continue
      const info = await safeGet(record.id)
      if (stopped || batch.closed) return
      if (!info) {
        if (await markDeletedChild(batch, record)) {
          log(`batch ${batch.shortID}: ${record.agent} session was deleted while offline`)
        }
        continue
      }
      if (typeof info.title === "string" && info.title) record.title = info.title
      const outcome = typeof info.outcome === "string" ? info.outcome : ""
      if (outcome === "succeeded" || outcome === "failed" || outcome === "interrupted") {
        const type =
          outcome === "succeeded"
            ? "session.execution.succeeded"
            : outcome === "failed"
              ? "session.execution.failed"
              : "session.execution.interrupted"
        await onEnd(type, { sessionID: record.id })
      }
    }
    if (stopped || batch.closed) return

    // A child whose outcome was never persisted (server restarted before the
    // terminal state was written) would otherwise keep the batch open forever.
    // Mark it unknown and let the normal close/fallback paths run.
    for (const record of [...batch.children.values()]) {
      if (stopped || batch.closed) return
      if (record.reported) continue
      if (record.status === "created" || record.status === "running") {
        record.reported = true
        record.status = "unknown"
        record.report = "(The subagent finished while the Office Manager was offline and its outcome was not persisted.)"
        batch.active.delete(record.id)
        batch.queue.push(reportItem(record))
        log(`batch ${batch.shortID}: ${record.agent} marked unknown (outcome never persisted)`)
      }
    }

    // Deliver a stored-but-undelivered conclusion without asking the analyst
    // again. parentHasDelivery prevents a duplicate if the prompt reached the
    // parent just before the runtime stopped.
    if (batch.conclusion && !batch.conclusion.delivered) {
      let delivered = false
      try {
        delivered = await deliverStoredConclusion(batch)
      } catch (error) {
        warn(`batch ${batch.shortID}: could not deliver recovered conclusion`, error)
        if (!stopped && !batch.closed) {
          try {
            await deliverFailure(batch, `Could not deliver recovered conclusion: ${describe(error)}`)
          } catch (deliveryError) {
            warn(`batch ${batch.shortID}: recovery fallback delivery failed`, deliveryError)
          }
          if (!batch.closed && !stopped) closeBatch(batch, "recovery delivery failed; fallback delivered")
        }
        return
      }
      if (!delivered || stopped || batch.closed) return
      batch.conclusion = { ...batch.conclusion, delivered: true }
      await persistState()
      if (stopped || batch.closed) return
    }

    if (batch.queue.length > 0) {
      startBatchProcessing(batch)
    } else if ([...batch.children.values()].every((record) => record.reported) && !hasPendingWork(batch)) {
      closeBatch(batch, "recovered batch already complete")
    } else {
      void persistState()
    }
  }

  function normalizeOptions(opts) {
    const watchedRaw = opts.watchedAgents
    const watchesAll = watchedRaw === "*" || watchedRaw === true
    const watchedList =
      Array.isArray(watchedRaw) && watchedRaw.length > 0
        ? watchedRaw.filter((value) => typeof value === "string" && value.trim()).map((value) => value.trim())
        : DEFAULT_WATCHED_AGENTS

    const modelAliases = normalizeAliases(opts.modelAliases)
    return {
      watchesAll,
      watchedAgents: new Set(watchedList),
      minChildren: positiveInt(opts.minChildren, DEFAULTS.minChildren, 1),
      settleMs: positiveInt(opts.settleMs, DEFAULTS.settleMs, 0),
      maxReportChars: positiveInt(opts.maxReportChars, DEFAULTS.maxReportChars, 1_000),
      managerTimeoutMs: positiveInt(opts.managerTimeoutMs, DEFAULTS.managerTimeoutMs, 1_000),
      recoveryTtlMs: positiveInt(opts.recoveryTtlMs, DEFAULTS.recoveryTtlMs, 60_000),
      modelAliases,
    }
  }
}

function normalizeAliases(raw) {
  const aliases = new Map(Object.entries(DEFAULT_MODEL_ALIASES))
  if (raw && typeof raw === "object" && !Array.isArray(raw)) {
    for (const [name, target] of Object.entries(raw)) {
      const key = String(name).trim().toLowerCase()
      if (!key) continue
      if (target === null || target === false || (typeof target === "string" && !target.trim())) {
        aliases.delete(key)
      } else if (typeof target === "string") {
        aliases.set(key, target.trim())
      }
    }
  }
  return aliases
}

function teamCommandDescription(options) {
  const names = [...options.modelAliases.keys()]
  return names.length > 0 ? `${TEAM_COMMAND_DESCRIPTION} (aliases: ${names.join(", ")})` : TEAM_COMMAND_DESCRIPTION
}

// -----------------------------------------------------------------------------
// Pure helpers
// -----------------------------------------------------------------------------

function sharedRegistry() {
  let registry = globalThis[RUNTIME_REGISTRY]
  if (!registry || typeof registry !== "object") registry = {}
  if (!("current" in registry)) registry.current = null
  if (!("lastState" in registry)) registry.lastState = null
  if (!("epoch" in registry) || typeof registry.epoch !== "number") registry.epoch = 0
  if (!(registry.pendingManagerModels instanceof Map)) registry.pendingManagerModels = new Map()
  globalThis[RUNTIME_REGISTRY] = registry
  return registry
}

async function persistPendingModels(storage) {
  if (!storage || typeof storage.set !== "function") return
  const pending = sharedRegistry().pendingManagerModels
  const now = Date.now()
  const entries = []
  for (const [parentID, entry] of pending) {
    if (!entry || entry.expiresAt <= now) {
      pending.delete(parentID)
      continue
    }
    entries.push({ parentID, model: entry.model ?? null, expiresAt: entry.expiresAt })
  }
  try {
    if (entries.length === 0 && typeof storage.remove === "function") {
      await storage.remove(PENDING_STORAGE_KEY)
    } else {
      await storage.set(PENDING_STORAGE_KEY, { version: 2, savedAt: now, models: entries })
    }
  } catch (error) {
    warn("could not save pending model choices", error)
  }
}

function setPendingManagerModel(parentID, model) {
  sharedRegistry().pendingManagerModels.set(parentID, {
    model: model ?? null,
    expiresAt: Date.now() + PENDING_MODEL_TTL_MS,
  })
}

function peekPendingReservation(parentID) {
  const pending = sharedRegistry().pendingManagerModels
  const entry = pending.get(parentID)
  if (!entry) return null
  if (!(entry.expiresAt > Date.now())) {
    pending.delete(parentID)
    return null
  }
  return entry
}

function claimPendingReservation(parentID) {
  const entry = peekPendingReservation(parentID)
  if (!entry) return { found: false, model: null }
  sharedRegistry().pendingManagerModels.delete(parentID)
  return { found: true, model: entry.model ?? null }
}

function parseTeamCommand(raw) {
  const tokens = (typeof raw === "string" ? raw : "").match(/"[^"]*"|'[^']*'|\S+/g) ?? []
  const task = []
  let modelSpec = null
  let optionsEnded = false
  for (let index = 0; index < tokens.length; index += 1) {
    const token = tokens[index]
    if (optionsEnded) {
      task.push(token)
      continue
    }
    if (token === "--") {
      optionsEnded = true
      continue
    }
    if (token === "--model" || token === "-m") {
      const next = tokens[index + 1]
      if (!next || next === "--model" || next === "-m") {
        throw new Error("ag_team: --model needs a value, e.g. --model flash (or --model provider/model)")
      }
      modelSpec = stripQuotes(next)
      index += 1
    } else if (token.startsWith("--model=") || token.startsWith("-m=")) {
      const value = stripQuotes(token.slice(token.indexOf("=") + 1))
      if (!value) throw new Error("ag_team: --model needs a value, e.g. --model flash (or --model provider/model)")
      modelSpec = value
    } else {
      task.push(token)
    }
  }
  return { task: task.join(" ").trim(), modelSpec }
}

function stripQuotes(value) {
  if (value.length >= 2) {
    const first = value[0]
    const last = value[value.length - 1]
    if ((first === '"' && last === '"') || (first === "'" && last === "'")) return value.slice(1, -1)
  }
  return value
}

function splitModelSpec(value) {
  const hash = value.indexOf("#")
  return {
    base: (hash >= 0 ? value.slice(0, hash) : value).trim(),
    variant: hash >= 0 ? value.slice(hash + 1).trim() || undefined : undefined,
  }
}

async function resolveModel(ctx, spec, aliases = new Map()) {
  const raw = String(spec).trim()
  if (!raw) throw new Error("ag_team: --model needs a value")
  const parsed = splitModelSpec(raw)
  let base = parsed.base
  let variant = parsed.variant
  let aliasUsed = null
  const aliasTarget = aliases.get(base.toLowerCase())
  if (aliasTarget) {
    aliasUsed = base
    const target = splitModelSpec(aliasTarget)
    base = target.base
    if (!variant) variant = target.variant
  }

  let providerID
  let modelID = base
  const slash = base.indexOf("/")
  if (slash >= 0) {
    providerID = base.slice(0, slash)
    modelID = base.slice(slash + 1)
  }
  if (!modelID) throw new Error(`ag_team: invalid model "${raw}"`)

  let models = []
  try {
    models = normalizeModelList(await ctx.model?.list?.())
  } catch {
    models = []
  }
  const idsOf = (model) => [model?.id, model?.modelID].filter((value) => typeof value === "string")
  const describeModel = (model) => `${model?.providerID}/${idsOf(model)[0]}`
  const labelModel = (model) => {
    const id = idsOf(model)[0]
    const name = typeof model?.name === "string" ? model.name : ""
    return name && name !== id ? `${describeModel(model)} (${name})` : describeModel(model)
  }

  let match = models.find(
    (model) => idsOf(model).includes(modelID) && (!providerID || model?.providerID === providerID),
  )
  if (!match && !providerID) {
    const lower = modelID.toLowerCase()
    const named = models.filter(
      (model) =>
        idsOf(model).some((value) => value.toLowerCase() === lower) ||
        String(model?.name ?? "").toLowerCase() === lower,
    )
    if (named.length === 1) {
      match = named[0]
    } else if (named.length === 0) {
      // Accept a unique prefix (e.g. "deepseek" or "muse"), then a unique
      // substring. Ambiguous input lists the candidates instead of guessing.
      const starts = models.filter(
        (model) =>
          idsOf(model).some((value) => value.toLowerCase().startsWith(lower)) ||
          String(model?.name ?? "").toLowerCase().startsWith(lower),
      )
      const pool =
        starts.length > 0
          ? starts
          : models.filter(
              (model) =>
                idsOf(model).some((value) => value.toLowerCase().includes(lower)) ||
                String(model?.name ?? "").toLowerCase().includes(lower),
            )
      if (pool.length === 1) {
        match = pool[0]
      } else if (pool.length > 1) {
        const shown = pool.slice(0, 8).map(labelModel).join(", ")
        const more = pool.length > 8 ? `, ... (${pool.length} matches)` : ""
        throw new Error(
          `ag_team: model "${raw}" is ambiguous; matches: ${shown}${more}. Use provider/model or a more specific id.`,
        )
      }
    }
  }
  if (!match && providerID && models.length === 0) {
    // Model registry unavailable: trust an explicit provider/model pair.
    const ref = { providerID, id: modelID }
    if (variant) ref.variant = variant
    return ref
  }
  if (!match) {
    const aliasNames = [...aliases.keys()]
    const aliasHint = aliasNames.length > 0 ? `an alias (${aliasNames.join(", ")}), ` : ""
    const aliasNote = aliasUsed ? ` (alias "${aliasUsed}" -> "${base}")` : ""
    throw new Error(
      `ag_team: unknown model "${raw}"${aliasNote}. Use ${aliasHint}provider/model (for example opencode/deepseek-v4.1-flash-free), a unique model id/prefix, or "default".`,
    )
  }
  const ref = { providerID: match.providerID, id: idsOf(match)[0] }
  if (variant) ref.variant = variant
  return ref
}

function modelToString(model) {
  if (typeof model === "string") return model
  if (!model || typeof model !== "object") return ""
  const base = `${model.providerID}/${model.id}`
  return model.variant ? `${base}#${model.variant}` : base
}

function normalizeModelList(result) {
  if (Array.isArray(result)) return result
  if (!result || typeof result !== "object") return []
  if (Array.isArray(result.data)) return result.data
  if (Array.isArray(result.models)) return result.models
  if (Array.isArray(result.items)) return result.items
  if (result instanceof Map) return [...result.values()]
  if (typeof result[Symbol.iterator] === "function") {
    try {
      const list = [...result]
      if (list.length > 0) return list
    } catch {
      /* not iterable after all */
    }
  }
  const values = Object.values(result).filter(
    (value) => value && typeof value === "object" && typeof value.providerID === "string",
  )
  return values
}

function buildTeamPrompt(task, model, options = {}) {
  const text = task.trim() || "review the current changes"
  const minimum = Math.max(2, options.minChildren ?? DEFAULTS.minChildren)
  const watched =
    options.watchedAgents && options.watchedAgents.size > 0 ? [...options.watchedAgents] : DEFAULT_WATCHED_AGENTS
  const roster = options.watchesAll
    ? "any fitting specialist subagents (for example `code-reviewer`, `architect-reviewer`, `test-automator`, `performance-engineer`, `debugger`)"
    : `these watched specialist subagents: ${watched.map((agent) => `\`${agent}\``).join(", ")}`
  const lines = [
    `Run a parallel specialist batch for this task: ${text}`,
    "",
    "How to run it:",
    `- Start at least ${minimum} of ${roster} in parallel in one step (multiple \`subagent\` tool calls). Pick the roles that fit the task. If no task is given, run \`code-reviewer\` and \`architect-reviewer\` on the current changes.`,
    "- Give each subagent a clear, self-contained task and ask it to end with a concise report of findings with file and line references.",
  ]
  if (model) {
    const ref = modelToString(model)
    lines.push(
      `- Use model \`${ref}\` for every specialist subagent in this batch (pass \`model: "${ref}"\` to each \`subagent\` call). The Office Manager analyst is already configured to use this model for this batch.`,
    )
  }
  lines.push(
    "- Do not analyze, summarize, or repeat individual subagent reports yourself.",
    "- The Office Manager plugin reads each report as it arrives, analyzes it in the background, and delivers one `[Office Manager - final conclusion]` message to this session after the known subagents finish. If an updated conclusion for the same batch arrives later, treat it as superseding the earlier one.",
    "- Wait for that message, then present its consolidated conclusion to me as the final answer for this batch.",
    "",
    "Status: while the batch is in flight you are running the specialist subagents plus one hidden Office Manager analyst (3 agents total). The TUI may show only the subagent count; the manager is tracked by the plugin and does not appear as a separate subagent. Reports arrive incrementally — the manager analyzes each as it lands. The final conclusion arrives only after the last known subagent finishes.",
  )
  return lines.join("\n")
}

function positiveInt(value, fallback, min) {
  const number = Number(value)
  if (!Number.isFinite(number) || number < min) return fallback
  return Math.floor(number)
}

function pickModelRef(model) {
  const ref = { providerID: model.providerID, id: model.id }
  if (model.variant) ref.variant = model.variant
  return ref
}

function extractLastAssistantText(messages) {
  if (!Array.isArray(messages)) return ""
  for (let index = messages.length - 1; index >= 0; index -= 1) {
    const message = messages[index]
    if (!message || message.type !== "assistant" || !Array.isArray(message.content)) continue
    const text = message.content
      .filter((part) => part && part.type === "text" && typeof part.text === "string")
      .map((part) => part.text)
      .join("\n")
      .trim()
    if (text) return text
  }
  return ""
}

function isFinalConclusion(text) {
  const trimmed = String(text ?? "").trim()
  if (!trimmed) return false
  if (/^RUNNING\s+ANALYSIS\b/i.test(trimmed)) return false
  return /FINAL\s+CONCLUSION/i.test(trimmed) && /Executive\s+summary/i.test(trimmed)
}

function truncate(text, max) {
  if (typeof text !== "string") return ""
  if (text.length <= max) return text
  return `${text.slice(0, max)}\n\n[...truncated ${text.length - max} characters]`
}

function sleep(ms, signal) {
  return new Promise((resolve) => {
    if (signal?.aborted) {
      resolve()
      return
    }
    let timer = null
    const done = () => {
      if (timer) clearTimeout(timer)
      signal?.removeEventListener("abort", done)
      resolve()
    }
    timer = setTimeout(done, ms)
    timer.unref?.()
    signal?.addEventListener("abort", done, { once: true })
  })
}

function formatError(error) {
  if (!error) return ""
  if (typeof error === "string") return error
  if (typeof error.message === "string" && error.message) return error.message
  try {
    return JSON.stringify(error)
  } catch {
    return String(error)
  }
}

function describe(error) {
  if (error instanceof Error) return error.message
  return formatError(error) || String(error)
}

function log(...args) {
  console.log(`[${PLUGIN_ID}]`, ...args)
}

function warn(...args) {
  console.warn(`[${PLUGIN_ID}]`, ...args)
}
