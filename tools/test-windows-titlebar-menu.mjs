/**
 * Native Windows title-bar regression. Uses the built app, a scratch profile
 * and actual Win32 mouse input, not HTMLElement.click/CDP mouse events.
 *
 * npm run build:all
 * node tools/test-windows-titlebar-menu.mjs
 * node tools/test-windows-titlebar-menu.mjs --exe <candidate.exe>
 * Optional --negative-control restores a drag hit area in the test instance only.
 *
 * A visible interactive Windows desktop is required. The script refuses to
 * click if the window at the physical point is not the spawned test process.
 */
import assert from 'node:assert/strict'
import { spawn, execFile } from 'node:child_process'
import { mkdtemp, mkdir, cp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'
import { promisify } from 'node:util'
import { setTimeout as sleep } from 'node:timers/promises'

if (process.platform !== 'win32') {
  console.log('SKIP: native Windows title-bar test requires Windows.')
  process.exit(0)
}
const run = promisify(execFile)
const repo = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const shellDir = join(repo, 'apps/shell')
const require = createRequire(join(shellDir, 'package.json'))
const option = process.argv.indexOf('--exe')
const packaged = option !== -1
const electron = packaged ? resolve(process.argv[option + 1]) : require('electron')
const negative = process.argv.includes('--negative-control')
const testSkills = process.argv.includes('--skills')
const profile = await mkdtemp(join(tmpdir(), 'bigdog-menu-regression-'))
assert(basename(profile).startsWith('bigdog-menu-regression-'))
await writeFile(join(profile, 'app-settings.json'), JSON.stringify({ onboardingSeen: true }))
if (testSkills) {
  await mkdir(join(profile, 'skills'), { recursive: true })
  await cp(join(repo, 'skills/recommended/business-plan'), join(profile, 'skills/business-plan'), {
    recursive: true,
  })
}
const { ELECTRON_RUN_AS_NODE: _runAsNode, NODE_OPTIONS: _nodeOptions, ...hostEnv } = process.env
const child = spawn(
  electron,
  ['--inspect=127.0.0.1:0', '--user-data-dir=' + profile, ...(packaged ? [] : [shellDir])],
  {
    cwd: packaged ? dirname(electron) : shellDir,
    env: {
      ...hostEnv,
      GENOFFICE_USER_DATA: profile,
      GENOFFICE_E2E: '1',
      GENOFFICE_LANG: 'zh',
      GENOFFICE_NO_SPARE_VIEW: '1',
    },
    windowsHide: false,
    stdio: ['ignore', 'pipe', 'pipe'],
  },
)
let output = ''
child.stdout.on('data', (b) => {
  output = (output + b.toString()).slice(-16000)
})
child.stderr.on('data', (b) => {
  output = (output + b.toString()).slice(-16000)
})
let socket
let seq = 0
const pending = new Map()
async function waitFor(fn, label, timeout = 20000) {
  const deadline = Date.now() + timeout
  let lastError
  do {
    if (child.exitCode !== null) throw Error('Test Electron exited: ' + child.exitCode)
    try {
      const result = await fn()
      if (result) return result
    } catch (err) {
      lastError = err
    }
    await sleep(120)
  } while (Date.now() < deadline)
  throw Error('Timed out: ' + label + (lastError ? ' (' + lastError.message + ')' : ''))
}
async function inspector(method, params = {}) {
  const id = ++seq
  return new Promise((accept, reject) => {
    const timer = setTimeout(() => {
      pending.delete(id)
      reject(Error('Inspector request timed out: ' + method))
    }, 12000)
    pending.set(id, {
      accept: (v) => {
        clearTimeout(timer)
        accept(v)
      },
      reject: (err) => {
        clearTimeout(timer)
        reject(err)
      },
    })
    socket.send(JSON.stringify({ id, method, params }))
  })
}
async function evaluate(expression) {
  const result = await inspector('Runtime.evaluate', {
    expression,
    awaitPromise: true,
    returnByValue: true,
  })
  if (result.exceptionDetails)
    throw Error(result.exceptionDetails.exception?.description ?? result.exceptionDetails.text)
  return result.result.value
}
const main = 'process.mainModule.require("electron")'
const domRect = String.raw`(() => {
  const b = document.querySelector('.tab-app-menu-btn');
  if (!b) return null;
  const r = b.getBoundingClientRect();
  return { x: r.x, y: r.y, width: r.width, height: r.height,
    region: getComputedStyle(b).getPropertyValue('-webkit-app-region').trim() };
})()`
const getWindow = String.raw`(async () => {
  const { BrowserWindow } = ${main};
  for (const w of BrowserWindow.getAllWindows()) {
    if (!w.isDestroyed() && w.webContents.getURL().includes('/renderer/index.html')) {
      const r = await w.webContents.executeJavaScript(${JSON.stringify(domRect)}).catch(() => null);
      if (r?.width > 0) return w.id;
    }
  }
  return null;
})()`

// DPI-aware Win32 input; validate HWND, PID, foreground and hit root immediately
// before sending down/up. No input is sent to any other app or background HWND.
const native = String.raw`Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class BigDogNativeMouse {
  [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X; public int Y; }
  [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr context);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
  [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(POINT point);
  [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT p);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hwnd);
  [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint x, uint y, uint data, UIntPtr extra);
  public static void Click(long hwnd, int pid, int x, int y) {
    try { SetProcessDpiAwarenessContext(new IntPtr(-4)); } catch (EntryPointNotFoundException) {}
    IntPtr expected = new IntPtr(hwnd);
    uint actual;
    GetWindowThreadProcessId(expected, out actual);
    if (actual != (uint)pid) throw new Exception("Refusing click: HWND is not owned by the test process.");
    SetForegroundWindow(expected);
    System.Threading.Thread.Sleep(150);
    POINT p = new POINT { X=x, Y=y };
    POINT old;
    if (!GetCursorPos(out old)) throw new Exception("Cannot read interactive cursor position.");
    if (GetForegroundWindow() != expected || GetAncestor(WindowFromPoint(p), 2) != expected)
      throw new Exception("Refusing click: test HWND is not foreground or point hits another window.");
    try {
      if (!SetCursorPos(x, y)) throw new Exception("Cannot position interactive cursor.");
      System.Threading.Thread.Sleep(60);
      if (GetForegroundWindow() != expected || GetAncestor(WindowFromPoint(p), 2) != expected)
        throw new Exception("Refusing click: foreground changed.");
      mouse_event(0x0002, 0, 0, 0, UIntPtr.Zero);
      System.Threading.Thread.Sleep(45);
      mouse_event(0x0004, 0, 0, 0, UIntPtr.Zero);
    } finally { SetCursorPos(old.X, old.Y); }
  }
}
'@
`
async function click({ hwnd, x, y }) {
  assert(/^\d+$/.test(hwnd) && Number.isInteger(x) && Number.isInteger(y))
  const source =
    "$ErrorActionPreference='Stop'\n" +
    native +
    '\n[BigDogNativeMouse]::Click(' +
    hwnd +
    ',' +
    child.pid +
    ',' +
    x +
    ',' +
    y +
    ')'
  await run(
    'powershell.exe',
    [
      '-NoProfile',
      '-NonInteractive',
      '-EncodedCommand',
      Buffer.from(source, 'utf16le').toString('base64'),
    ],
    { windowsHide: true, timeout: 20000 },
  )
}

let passed = false
try {
  const address = await waitFor(
    () => output.match(/Debugger listening on (ws:\/\/127\.0\.0\.1:\d+\/[^\s]+)/)?.[1],
    'loopback inspector',
    25000,
  )
  socket = new WebSocket(address)
  await new Promise((accept, reject) => {
    socket.addEventListener('open', accept, { once: true })
    socket.addEventListener('error', reject, { once: true })
  })
  socket.addEventListener('message', ({ data }) => {
    const msg = JSON.parse(data)
    if (!msg.id || !pending.has(msg.id)) return
    const p = pending.get(msg.id)
    pending.delete(msg.id)
    if (msg.error) p.reject(Error(msg.error.message))
    else p.accept(msg.result)
  })
  await inspector('Runtime.enable')
  const id = await waitFor(() => evaluate(getWindow), 'real shell title bar', 45000)
  const win = main + '.BrowserWindow.fromId(' + id + ')'
  const info = await evaluate(String.raw`(async () => {
    const e = ${main}, w = ${win};
    const area = e.screen.getDisplayMatching(w.getBounds()).workArea;
    w.unmaximize();
    w.setBounds({x: area.x+20, y: area.y+20, width: Math.min(1180,area.width-40), height: Math.min(790,area.height-40)});
    w.show(); w.focus();
    const menu=e.Menu.getApplicationMenu();
    if (!menu) throw new Error('No native application menu');
    const receipt=globalThis.__bigdogNativeMenuRegression={shown:0,closed:0,items:menu.items.length};
    menu.on('menu-will-show',()=>receipt.shown++);
    menu.on('menu-will-close',()=>receipt.closed++);
    return { region:(await w.webContents.executeJavaScript(${JSON.stringify(domRect)})).region, items:receipt.items,
      profile:e.app.getPath('userData') };
  })()`)
  assert.equal(resolve(info.profile), resolve(profile), 'must launch a scratch profile')
  assert.equal(info.region, 'no-drag', 'the real draggable title bar must exclude the menu button')
  assert(info.items > 0)
  await sleep(300)
  const receipt = () => evaluate('globalThis.__bigdogNativeMenuRegression')
  async function point(fx, fy) {
    return evaluate(String.raw`(async () => {
      const e=${main},w=${win};
      const r=await w.webContents.executeJavaScript(${JSON.stringify(domRect)});
      const b=w.getContentBounds(),p=e.screen.dipToScreenPoint({x:Math.round(b.x+r.x+r.width*${fx}),y:Math.round(b.y+r.y+r.height*${fy})});
      const h=w.getNativeWindowHandle();
      return {hwnd:(h.length===8?h.readBigUInt64LE():BigInt(h.readUInt32LE())).toString(),x:p.x,y:p.y};
    })()`)
  }
  if (negative) {
    // Force an actual drag hit region in the isolated app as a test control.
    await evaluate(
      String.raw`${win}.webContents.executeJavaScript("document.querySelector('.tab-app-menu-btn').style.setProperty('-webkit-app-region','drag','important')")`,
    )
    await sleep(500)
    const before = (await receipt()).shown
    await click(await point(0.5, 0.5))
    await sleep(350)
    assert.equal((await receipt()).shown, before, 'negative control unexpectedly opened the menu')
    await evaluate(
      String.raw`${win}.webContents.executeJavaScript("document.querySelector('.tab-app-menu-btn').style.removeProperty('-webkit-app-region')")`,
    )
    await sleep(300)
    console.log('PASS: a draggable hit region does not produce a native menu popup.')
  }
  for (const [name, x, y] of [
    ['center', 0.5, 0.5],
    ['left edge', 0.12, 0.5],
    ['right edge', 0.88, 0.5],
  ]) {
    const before = await receipt()
    await click(await point(x, y))
    await waitFor(
      async () => (await receipt()).shown === before.shown + 1,
      'native menu opened at ' + name,
      5000,
    )
    await evaluate(String.raw`${main}.Menu.getApplicationMenu().closePopup(${win})`)
    await waitFor(
      async () => (await receipt()).closed >= before.closed + 1,
      'native menu closed',
      5000,
    )
    console.log('PASS: physical Windows click at ' + name + ' opened the native application menu.')
  }
  if (testSkills) {
    // Actual IPC and actual composer UI. DOM clicks here only select a skill;
    // the title-bar checks above always use physical Windows mouse input.
    const renderer = (expression) =>
      evaluate(win + '.webContents.executeJavaScript(' + JSON.stringify(expression) + ')')
    const entries = await renderer('window.aiOffice.skillsList()')
    const entry = entries.find((s) => s.name === 'business-plan')
    assert(entry && entry.title === '商业计划书' && entry.displayDescription.includes('商业计划'))
    assert.equal('path' in entry, false)
    assert(entry.description.includes('business plan'))
    // The home starts on Recent files, not the assistant conversation.
    await renderer('window.aiOfficeWorkspaceAgent.openHome()')
    await waitFor(
      () =>
        renderer(
          "Boolean([...document.querySelectorAll('.ai-plus-btn')].find(b=>b.getBoundingClientRect().width > 0))",
        ),
      'home composer skill picker',
    )
    await renderer(
      "[...document.querySelectorAll('.ai-plus-btn')].find(b=>b.getBoundingClientRect().width > 0).click()",
    )
    await waitFor(
      () =>
        renderer(
          "Boolean([...document.querySelectorAll('.ai-plus-item')].find(b=>b.textContent.trim()==='技能'))",
        ),
      'skills menu item',
    )
    await renderer(
      "[...document.querySelectorAll('.ai-plus-item')].find(b=>b.textContent.trim()==='技能').click()",
    )
    await waitFor(
      () =>
        renderer(
          "Array.from(document.querySelectorAll('.ai-plus-skill-name')).some(n=>n.textContent==='商业计划书')",
        ),
      'localized catalog title',
    )
    await renderer(
      "Array.from(document.querySelectorAll('.ai-plus-skill-name')).find(n=>n.textContent==='商业计划书').closest('button').click()",
    )
    await waitFor(
      () =>
        renderer(
          "document.querySelector('.ai-skill-chip[data-skill-id=\"business-plan\"] .ai-skill-chip-name')?.textContent==='商业计划书'",
        ),
      'localized attached skill chip',
    )
    await renderer(
      'document.querySelector(\'.ai-skill-chip[data-skill-id="business-plan"] .ai-skill-chip-remove\').click()',
    )
    assert.equal(
      await renderer(
        'Boolean(document.querySelector(\'.ai-skill-chip[data-skill-id="business-plan"]\'))',
      ),
      false,
    )
    console.log(
      'PASS: real shell IPC, localized picker, chip and stable skill ID work together; no model request sent.',
    )
  }
  console.log(
    JSON.stringify({
      ...(await receipt()),
      cssRegion: info.region,
      packaged,
      version: await evaluate(main + '.app.getVersion()'),
    }),
  )
  passed = true
} catch (error) {
  console.error(error)
  console.error(output.slice(-4000))
  process.exitCode = 1
} finally {
  if (socket?.readyState === WebSocket.OPEN) {
    try {
      await evaluate(main + '.app.quit(); true')
    } catch {}
    socket.close()
  }
  const deadline = Date.now() + 5000
  while (child.exitCode === null && Date.now() < deadline) await sleep(100)
  if (child.exitCode === null && child.pid) child.kill()
  if (passed) {
    // This is only the resolved mkdtemp directory created above.
    if (
      resolve(dirname(profile)) === resolve(tmpdir()) &&
      basename(profile).startsWith('bigdog-menu-regression-')
    )
      await rm(profile, { recursive: true, force: true }).catch(() => {})
  } else console.error('Scratch profile retained for diagnostics:', profile)
}
