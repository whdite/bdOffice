import { createServer, request, type Server } from 'node:http'
import { connect } from 'node:net'
import { chmod, lstat, unlink } from 'node:fs/promises'
import { authentic, localSocket, localToken, type LocalRole } from './local'
import { PROTOCOL_VERSION } from './protocol'

type Service = 'host' | 'gateway'
type Call = (
  role: LocalRole,
  route: string,
  input: unknown,
  includeEffects: boolean,
) => unknown | Promise<unknown>
const LIMIT = 4 * 1024 * 1024
export async function localCall<T>(
  home: string,
  service: Service,
  role: LocalRole,
  route: string,
  body: unknown,
  signal?: AbortSignal,
): Promise<T> {
  const token = await localToken(home, role)
  return new Promise<T>((resolve, reject) => {
    const req = request(
      {
        socketPath: localSocket(home, service),
        path: '/v1/' + route,
        method: 'POST',
        headers: {
          authorization: 'Bearer ' + token,
          'content-type': 'application/json',
          ...(service === 'gateway' && route.startsWith('delivery/')
            ? { 'x-bigdog-receipt-metrics': '1' }
            : {}),
        },
        signal: signal ?? AbortSignal.timeout(15000),
      },
      (res) => {
        let length = 0
        const chunks: Buffer[] = []
        res.on('data', (chunk: Buffer) => {
          length += chunk.length
          if (length > LIMIT) res.destroy(new Error('ipc_response_too_large'))
          else chunks.push(chunk)
        })
        res.on('error', reject)
        res.on('end', () => {
          try {
            const result = JSON.parse(Buffer.concat(chunks).toString('utf8'))
            if (res.statusCode !== 200) throw Error(result.error ?? 'local_service_error')
            if (result.version !== PROTOCOL_VERSION) throw Error('incompatible_local_protocol')
            resolve(result.value)
          } catch (err) {
            reject(err)
          }
        })
      },
    )
    req.on('error', reject)
    req.end(JSON.stringify({ version: PROTOCOL_VERSION, body }))
  })
}
async function listen(server: Server, path: string) {
  const once = () =>
    new Promise<void>((resolve, reject) => {
      const err = (e: Error) => {
        server.off('listening', ok)
        reject(e)
      }
      const ok = () => {
        server.off('error', err)
        resolve()
      }
      server.once('error', err)
      server.once('listening', ok)
      server.listen(path)
    })
  try {
    await once()
  } catch (e) {
    if (process.platform === 'win32' || (e as NodeJS.ErrnoException).code !== 'EADDRINUSE') throw e
    const before = await lstat(path)
    const stale = await new Promise<boolean>((resolve) => {
      const s = connect(path)
      s.once('connect', () => {
        s.end()
        resolve(false)
      })
      s.once('error', (err: NodeJS.ErrnoException) => resolve(err.code === 'ECONNREFUSED'))
    })
    const after = await lstat(path)
    if (!stale || !after.isSocket() || before.ino !== after.ino || after.uid !== process.getuid?.())
      throw e
    await unlink(path)
    await once()
  }
  if (process.platform !== 'win32') await chmod(path, 0o600)
}
export async function localServer(
  home: string,
  service: Service,
  roles: LocalRole[],
  handler: Call,
) {
  const tokens = await Promise.all(
    roles.map(async (role) => ({ role, token: await localToken(home, role) })),
  )
  const server = createServer(async (req, res) => {
    const role = tokens.find((x) => authentic(req.headers.authorization, x.token))?.role
    const reply = (code: number, v: unknown) => {
      res.writeHead(code, { 'content-type': 'application/json', 'cache-control': 'no-store' })
      res.end(JSON.stringify(v))
    }
    try {
      if (!role || req.headers.origin) {
        reply(403, { error: 'local_pair_required' })
        return
      }
      if (req.method !== 'POST' || !req.url?.startsWith('/v1/')) {
        reply(404, { error: 'route_not_found' })
        return
      }
      let length = 0
      const chunks: Buffer[] = []
      for await (const chunk of req) {
        length += chunk.length
        if (length > LIMIT) {
          reply(413, { error: 'ipc_input_too_large' })
          return
        }
        chunks.push(chunk)
      }
      const wire = JSON.parse(Buffer.concat(chunks).toString('utf8'))
      if (wire.version !== PROTOCOL_VERSION) {
        reply(409, { error: 'incompatible_local_protocol' })
        return
      }
      const value = await handler(
        role,
        req.url.slice(4),
        wire.body,
        req.headers['x-bigdog-receipt-metrics'] === '1',
      )
      reply(200, { version: PROTOCOL_VERSION, value: value ?? null })
    } catch (err) {
      reply(400, {
        error: err instanceof Error ? err.message.slice(0, 600) : 'local_request_failed',
      })
    }
  })
  await listen(server, localSocket(home, service))
  return async () => {
    server.closeAllConnections()
    await new Promise<void>((done) => server.close(() => done()))
  }
}
