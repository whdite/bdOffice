# Architecture

The Electron Shell owns document tabs, provider settings and trusted IPC. Editor renderers own live document models. AI BigDog orchestrates tools through the shared AgentLoop and approval boundaries.

```mermaid
flowchart LR
  UI[Desktop / file chat] --> Task[Task service and durable ledger]
  Phone[Android] --> Remote[Authenticated encrypted transport]
  Remote --> Task
  Task --> Loop[AgentLoop and harness]
  Loop --> Live[Live editor adapters]
  Loop --> Headless[Headless document sessions]
  Loop --> Cua[Computer driver helper]
  Live --> Engine[Document engines]
  Headless --> Engine
  Engine --> Evidence[Save receipts and change evidence]
  Evidence --> Session[Session history and memory]
```

## Ownership

- A Session owns conversation and memory. A Task owns a goal, steps, budget and receipts. An Attempt is execution on a particular host.
- An open editor owns unsaved state. Headless edits must be saved through the normal save path before handing the file to an editor.
- Tool completion, saved output and verified output are distinct. Unknown effects require reconciliation before retry; imported history does not grant authority.
- Session deletion goes through a recycle bin. Permanent destruction is a user action, and original user documents are not Session cache.
- Screenshots for computer tools are bounded run context. An input action requires a subsequent observation before declaring its effect verified.

## Task results in 1.3.1

The task service records a single [task resolution](../packages/agent-core/src/task-resolution.ts) with a revision, state, reason and lists of saved and pending files. The conversation, task history and session context use this result. An interrupted response can still have a verified file. A tool completing by itself does not establish that the current version was saved.

[Display history](../apps/shell/src/main/workspace-agent/display-transcript.ts) and the [reply preview](../apps/shell/src/renderer/src/WorkspaceReply.tsx) keep full content available while folding progress and long answers. Outstanding decisions remain visible. The [model catalog](../packages/ai-provider/src/model-catalog.ts) supplies available choices. The chat picker uses the enabled set for each connection.

## Source map

| Module | Entry |
|---|---|
| Shell and IPC | `apps/shell/src/main/index.ts` |
| Global Agent and Office tools | `apps/shell/src/main/workspace-agent/` |
| Durable execution | `apps/shell/src/main/agent-tasks/` |
| Loop, budget and compaction | `packages/agent-core/src/` |
| Session storage and shared service | `packages/project-store/src/` |
| DOCX/PPTX/format conversion | `packages/*-engine`, `packages/*2*`, `packages/file-parse` |
| XLSX native sidecar | `apps/sheets/native/xlsx-engine/` |
| Host/mobile consistency | `apps/shell/src/main/mobile-host/`, `packages/remote-core/` |
| Computer observation/input | `packages/computer-use/` |

The desktop must be running to execute tasks. Remote queues can hold encrypted requests while it is offline. Session handoff is for idle/terminal sessions; running tools and unsaved editor models do not migrate between hosts.
