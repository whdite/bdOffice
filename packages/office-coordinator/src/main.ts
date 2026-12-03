import { startCoordinator } from './host'

try {
  const service = await startCoordinator()
  let closing = false
  const stop = async () => {
    if (closing) return
    closing = true
    await service.close()
  }
  process.once('SIGTERM', () => void stop())
  process.once('SIGINT', () => void stop())
} catch (error) {
  if ((error as NodeJS.ErrnoException).code !== 'EADDRINUSE') {
    process.stderr.write(String(error instanceof Error ? error.message : error) + '\n')
    process.exitCode = 1
  }
}
