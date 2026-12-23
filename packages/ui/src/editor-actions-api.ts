export const EDITOR_ACTION = 'editor-files:request'
export const EDITOR_OPEN = 'editor-files:open'
export const EDITOR_PROGRESS = 'editor-files:progress'
import type {
  OfficeMode,
  OfficeReply,
  OfficeRequest,
  WorkflowBridge,
} from '@genoffice/agent-core/office-workflows'
export type * from '@genoffice/agent-core/office-workflows'
export const WORKFLOW_CALL = 'editor-files:workflow'
export const WORKFLOW_STOP = 'editor-files:workflow-cancel'
export interface EditorFilesApi extends WorkflowBridge {
  request(input: OfficeRequest): Promise<OfficeReply>
  onOpen(callback: (mode: OfficeMode) => void): () => void
  onProgress(callback: (text: string) => void): () => void
}

type Receiver = (ev: unknown, value: string) => void
interface EditorIPC {
  invoke(channel: string, input: OfficeRequest): Promise<OfficeReply>
  invoke(
    channel: typeof WORKFLOW_CALL,
    id: string,
    name: string,
    input: Record<string, unknown>,
  ): ReturnType<WorkflowBridge['runWorkflow']>
  invoke(channel: typeof WORKFLOW_STOP, id: string): Promise<void>
  on(channel: string, listener: Receiver): unknown
  removeListener(channel: string, listener: Receiver): unknown
}

/** Sandboxed preload. The caller supplies an operation or an opaque handle,
 * never a file path, window id, channel name or destination granted to another tab. */
export function editorFilesBridge(ipc: EditorIPC): EditorFilesApi {
  return {
    runWorkflow: (id, name, input) => ipc.invoke(WORKFLOW_CALL, id, name, input),
    cancelWorkflow: (id) => ipc.invoke(WORKFLOW_STOP, id),
    request: (input) => ipc.invoke(EDITOR_ACTION, input),
    onOpen(callback) {
      const receive: Receiver = (_, mode) => callback(mode as OfficeMode)
      ipc.on(EDITOR_OPEN, receive)
      return () => {
        ipc.removeListener(EDITOR_OPEN, receive)
      }
    },
    onProgress(callback) {
      const receive: Receiver = (_, text) => callback(text)
      ipc.on(EDITOR_PROGRESS, receive)
      return () => {
        ipc.removeListener(EDITOR_PROGRESS, receive)
      }
    },
  }
}
