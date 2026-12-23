import { parentPort, workerData } from 'node:worker_threads'
import { runTools, type Run } from '@genoffice/pipelines/office/pipeline'

void runTools(workerData as Run).then(
  (results) => parentPort?.postMessage({ results }),
  (cause: unknown) =>
    parentPort?.postMessage({ error: cause instanceof Error ? cause.message : String(cause) }),
)
