<script setup>
import { version as mobileVersion } from '../../../package.json'
import { computed, nextTick, onUnmounted, ref, watch } from 'vue'
import { onHide, onShow } from '@dcloudio/uni-app'
import { SessionRefresh, nextSyncMs, activeState } from '../../lib/session-refresh.mjs'
import {
  routeName,
  isLoopback,
  connectWithRoute,
  LinkRecovery,
  authorizationFailure,
  connectionFailure,
} from '../../lib/connection-policy.mjs'
import {
  checkSelection,
  sendFiles,
  downloadFile,
  nativeDownloadSink,
  fileSize,
  fileGroup,
  fileGroups,
  visibleFiles,
  textContent,
  tablePreview,
  toBase64,
} from '../../lib/mobile-files.mjs'
import { HostClient, uniRequest } from '../../lib/host-client.mjs'
import { deviceIdentity } from '../../lib/device-identity.mjs'
import { DurableState, mobileStorage } from '../../lib/durable-state.mjs'
import {
  openRemoteServer,
  connectRemoteHost,
  enqueueRemote,
  openPairingInvitation,
} from '../../lib/remote-link.mjs'
import {
  parseMobileInvitation as parsePairingInvitation,
  isManagedServer,
} from '@bigdogoffice/remote-core/pairing'
import { scanPairing } from '../../lib/pairing-scan.mjs'
import { recentReceipts, matchesQueuedReceipt } from '../../lib/receipt-scope.mjs'
import AppIcon from '../../components/AppIcon.vue'
import SettingsView from '../../components/SettingsView.vue'
import SessionDrawer from '../../components/SessionDrawer.vue'
import AppSheet from '../../components/AppSheet.vue'
import BotBoard from '../../components/BotBoard.vue'
import OfficeWebPreview from '../../components/OfficeWebPreview.vue'
import { MobileBotClient, supportsBotBoard, botError } from '../../lib/bot-board.mjs'
import MessageContent from '../../components/MessageContent.vue'
import { createPushRegistration, noticeForAcceptedTask } from '../../lib/task-notice.mjs'
import {
  documentFileType,
  ensureDocumentExtension,
  artifactCapability,
} from '../../lib/document-file.mjs'
import {
  selectTask,
  taskTitle,
  taskStateLabel,
  taskOutcome,
  pendingPredecessor,
  permissionCopy,
  retryBudgetExhausted,
  retryBudgetReason,
  taskResultSummaries,
} from '../../lib/task-presentation.mjs'
import { canQueueOffline, blockCommand, deliverCommand } from '../../lib/outbox.mjs'
import {
  DraftLedger,
  newRequestId,
  normalizeHistory,
  taskLabels,
  userError,
  taskBudgetMessages,
} from '../../lib/state.mjs'

const resultLabels = {
  completed: '操作已完成',
  partial: '部分完成',
  failed: '操作未完成',
  cancelled: '操作已取消',
  undone: '操作已撤销',
  'undo-failed': '撤销未完成',
}
const taskReason = (code) =>
  ({
    ...taskBudgetMessages,
    execution_failed: '执行未完成，可重试继续。',
    device_offline: '等待执行电脑上线。',
    user_paused: '任务已暂停，可继续执行。',
    process_interrupted: '上次执行中断，需要核对状态。',
    approval_expired: '操作确认已过期，这次操作未执行。可重试任务并重新确认。',
    operation_not_completed: '请求中的操作未完成，可核对原因后重试。',
    result_not_verified: '交付结果待核验，请先查看文件与任务记录。',
    task_output_truncated: '回复达到输出上限，已保留本次进度。',
    task_stream_incomplete: '回复传输中断，请查看已完成的步骤后继续。',
  })[code] || '请核对任务状态后继续。'
const durable = new DurableState(mobileStorage())
const client = new HostClient(uniRequest, deviceIdentity, durable)
const botClient = new MobileBotClient(client, durable)
const botAvailable = ref(false),
  botPanel = ref(false),
  botHomes = ref([]),
  botHome = ref(null),
  botView = ref(null),
  botInitial = ref('board')
let probedOwner = '',
  supportsBoard = false,
  probing = false
const botUnread = computed(() => botHomes.value.reduce((sum, h) => sum + h.unread, 0))
const ledger = new DraftLedger(newRequestId, durable)
for (const item of durable.list()) {
  const split = item.key.indexOf('|')
  const catalog = durable.value.catalogs[item.key.slice(0, split)] || []
  if (
    catalog.some((session) => session.id === item.key.slice(split + 1) && session.kind === 'file')
  )
    blockCommand(durable, item, new Error('EDITOR_REQUIRED'))
}
const nativeReader = Boolean(globalThis.BigDogNative?.pdfPage)
const savedConnection = durable.value.connection || {}
const advancedConnection = ref(false),
  invitationText = ref(''),
  scannedInvitation = ref(null),
  pairingProgress = ref(''),
  relayOnly = ref(savedConnection.relayOnly === true),
  connectingAgain = ref(false)
let redeemedTicket = ''
const wifiPair = ref(savedConnection.wifi || null)
function pastedCode(event) {
  resetRestore()
  const raw = event.detail?.value?.trim() || ''
  invitationText.value = raw
  error.value = ''
  scannedInvitation.value = null
  if (!raw) return
  try {
    scannedInvitation.value = parsePairingInvitation(raw)
  } catch {
    /* keep incomplete input editable */
  }
}
function onPairError(reason) {
  if (
    isManagedServer(serverAddress.value) &&
    [
      'AUTH_INVALID',
      'TOKEN_EXPIRED',
      'AUTH_REQUIRED',
      'ACCOUNT_AUTH_REQUIRED',
      'DEVICE_REVOKED',
    ].includes(reason?.code || reason?.message)
  ) {
    error.value = '连接授权已失效，请在电脑上登录大狗云并重新扫码。'
    return
  }
  if (connectionFailure(reason))
    error.value = wifiPair.value
      ? '连接失败，请检查 Wi-Fi、电脑防火墙和局域网地址，地址变化后请重新扫码。'
      : '暂时无法连接，请检查电脑和手机的网络后重试。'
  else setError(reason)
}

async function scanInvitation(mode) {
  if (busy.value) return
  resetRestore()
  busy.value = true
  error.value = ''
  try {
    const text = await scanPairing(mode)
    invitationText.value = text
    scannedInvitation.value = parsePairingInvitation(text)
  } catch (reason) {
    if (reason?.message !== 'PAIRING_SCAN_CANCELLED') setError(reason)
  } finally {
    busy.value = false
  }
}
async function acceptInvitation() {
  if (busy.value) return
  resetRestore()
  error.value = ''
  let invite
  try {
    invite = parsePairingInvitation(invitationText.value)
  } catch (reason) {
    setError(reason)
    return
  }
  // Show the destination before redeeming any capability or replacing a saved connection.
  if (
    !scannedInvitation.value ||
    scannedInvitation.value.code !== invite.code ||
    scannedInvitation.value.host !== invite.host ||
    scannedInvitation.value.server !== invite.server ||
    scannedInvitation.value.ticket !== invite.ticket ||
    scannedInvitation.value.certificate !== invite.certificate
  ) {
    scannedInvitation.value = invite
    return
  }
  busy.value = true
  pairingProgress.value = '正在验证电脑邀请…'
  if (invite.certificate) {
    await remoteLink?.close().catch(() => {})
    remoteLink = undefined
    remoteServer = undefined
    remoteMode.value = false
    chosenRemote.value = serverAddress.value = remoteAccount.value = remotePassword.value = ''
    address.value = invite.server
    wifiPair.value = {
      server: invite.server,
      host: invite.host,
      name: invite.name,
      certificate: invite.certificate,
    }
    pairingCode.value = invite.code
    busy.value = false
    await connect()
    pairingProgress.value = ''
    if (connected.value) {
      redeemedTicket = ''
      invitationText.value = ''
      scannedInvitation.value = null
    }
    return
  }
  try {
    const server =
      redeemedTicket === invite.ticket &&
      remoteServer?.api.baseUrl === invite.server &&
      chosenRemote.value === invite.host
        ? remoteServer
        : await openPairingInvitation(invite, deviceName.value, deviceIdentity)
    redeemedTicket = invite.ticket
    wifiPair.value = null
    if (isManagedServer(invite.server)) relayOnly.value = true
    remoteServer = server
    remoteMode.value = true
    remotePassword.value = ''
    remoteAccount.value = ''
    serverAddress.value = invite.server
    chosenRemote.value = invite.host
    remoteDevices.value = server.devices
    pairingCode.value = invite.code
    pairingProgress.value = '正在连接电脑…'
  } catch (reason) {
    pairingProgress.value = ''
    onPairError(reason)
    return
  } finally {
    busy.value = false
  }
  await connect()
  pairingProgress.value = ''
  if (connected.value) {
    redeemedTicket = ''
    invitationText.value = ''
    scannedInvitation.value = null
  }
}
const remoteMode = ref(savedConnection.remoteMode || false),
  serverAddress = ref(savedConnection.serverAddress || ''),
  remoteAccount = ref(savedConnection.remoteAccount || ''),
  remotePassword = ref(''),
  remoteDevices = ref([]),
  chosenRemote = ref(savedConnection.chosenRemote || ''),
  routeLabel = ref('')
let remoteServer, remoteLink
let reconnecting = false
const recovery = new LinkRecovery()
const networkStatus = ref({ latency: null, checked: 0, retries: 0, blocked: false, note: '' })
let foreground = true
let probingLink = false
function linkState(note = '', latency = null) {
  networkStatus.value = {
    latency,
    checked: Date.now(),
    retries: recovery.failures,
    blocked: recovery.blocked,
    note,
  }
}
function requestRecovery(reason) {
  if (!connected.value || manualDisconnect || reason?.code === 'STALE_CONNECTION') return
  if (
    !authorizationFailure(reason) &&
    !connectionFailure(reason) &&
    !canQueueOffline(reason) &&
    reason?.code !== 'RATE_LIMITED'
  )
    return
  hostOnline.value = false
  if (recovery.due === Infinity || authorizationFailure(reason)) recovery.failed(reason, Date.now())
  if (recovery.blocked) onPairError(reason)
  linkState(
    recovery.blocked
      ? '请在电脑上核对授权后重新配对'
      : reason?.code === 'RATE_LIMITED'
        ? '服务繁忙，稍后自动重试'
        : '正在等待网络恢复',
  )
}
function linkBusy() {
  return (
    !foreground ||
    busy.value ||
    reconnecting ||
    probingLink ||
    sending.value ||
    transferBusy.value ||
    !!savingId.value ||
    !!downloadingId.value ||
    decisionBusy.value ||
    flushing
  )
}
async function checkLink(manual = false) {
  if (!connected.value || manualDisconnect) return
  if (manual) recovery.kick(Date.now(), true)
  if (!recovery.dueNow(Date.now(), linkBusy())) return
  const epoch = connectionEpoch,
    started = Date.now()
  probingLink = true
  try {
    const cap = await client.rpc('capabilities')
    if (epoch !== connectionEpoch) return
    capabilities(cap)
    recovery.reset()
    hostOnline.value = true
    syncError.value = ''
    linkState('连接正常', Date.now() - started)
    if (notice.value.startsWith('电脑暂时离线')) notice.value = ''
    pollDue = 0
    if (!selected.value) void refreshSessions()
    else void refreshChat(false, true)
    void flushOutbox()
  } catch (reason) {
    if (epoch !== connectionEpoch || reason?.code === 'STALE_CONNECTION') return
    if (authorizationFailure(reason) || reason?.code === 'RATE_LIMITED') {
      requestRecovery(reason)
      return
    }
    if (
      sending.value ||
      transferBusy.value ||
      savingId.value ||
      downloadingId.value ||
      decisionBusy.value ||
      flushing
    ) {
      recovery.kick(Date.now())
      return
    }
    if (remoteMode.value && remoteServer) {
      await reconnectRemote()
    } else {
      requestRecovery(reason)
      if (recovery.due === Infinity && !recovery.blocked) recovery.failed(reason, Date.now())
    }
  } finally {
    probingLink = false
  }
}

let connectionEpoch = 0
const routeText = computed(() =>
  !connected.value
    ? '未连接'
    : connectingAgain.value
      ? '正在重连'
      : !hostOnline.value
        ? '等待电脑上线'
        : remoteMode.value
          ? isManagedServer(serverAddress.value)
            ? '大狗云 · ' + routeName(routeLabel.value)
            : routeName(routeLabel.value)
          : wifiPair.value
            ? '同一 Wi-Fi · 加密直连'
            : '本机联调',
)
async function reconnectRemote() {
  if (
    transferBusy.value ||
    sending.value ||
    !remoteMode.value ||
    !connected.value ||
    !remoteServer ||
    reconnecting ||
    manualDisconnect ||
    recovery.blocked
  )
    return
  const epoch = connectionEpoch,
    server = remoteServer,
    id = chosenRemote.value
  const active = () =>
    epoch === connectionEpoch &&
    connected.value &&
    server === remoteServer &&
    chosenRemote.value === id
  reconnecting = true
  connectingAgain.value = true
  let link
  try {
    link = await connectWithRoute(connectRemoteHost, server, id, relayOnly.value)
    if (!active()) return
    const candidate = new HostClient(link.request, deviceIdentity, durable)
    await candidate.resume(link.base)
    if (!active()) return
    client.adopt(candidate)
    recovery.reset()
    linkState('连接已恢复')
    const previous = remoteLink
    remoteLink = link
    link = undefined
    selectionEpoch++
    catalogEpoch++
    catalogLoading = false
    loadingSessions.value = false
    const previousHistory = currentSync?.history
    resetRefresh()
    if (previousHistory && selected.value) {
      currentSync = new SessionRefresh(selected.value.id)
      currentSync.history = previousHistory
    }
    routeLabel.value = remoteLink.stats()?.mode || ''
    hostOnline.value = true
    syncError.value = ''
    error.value = ''
    void previous?.close().catch(() => {})
    if (notice.value.startsWith('电脑暂时离线')) notice.value = ''
    await refreshSessions()
    await refreshChat()
    void flushOutbox()
  } catch (reason) {
    if (active()) {
      hostOnline.value = false
      recovery.failed(reason, Date.now())
      if (recovery.blocked) onPairError(reason)
      linkState(recovery.blocked ? '请重新核对连接授权' : '连接中断，稍后自动重试')
    }
  } finally {
    await link?.close().catch(() => {})
    reconnecting = false
    connectingAgain.value = false
  }
}
async function selectRoute(forceRelay) {
  if (linkBusy()) return
  relayOnly.value = forceRelay
  if (durable.value.connection) {
    durable.value.connection.relayOnly = forceRelay
    durable.save()
  }
  recovery.reset()
  await reconnectRemote()
}
let networkTimer
let restoreTimer,
  restoreAttempts = 0
function resetRestore() {
  clearTimeout(restoreTimer)
  restoreAttempts = 0
}
function retrySaved(reason) {
  if (
    !connectionFailure(reason) ||
    manualDisconnect ||
    restoreAttempts >= 4 ||
    !durable.value.connection
  )
    return
  clearTimeout(restoreTimer)
  restoreTimer = setTimeout(() => {
    if (
      !connected.value &&
      !busy.value &&
      !advancedConnection.value &&
      !invitationText.value &&
      !manualDisconnect
    )
      void reconnectSaved(true)
  }, [2000, 5000, 10000, 20000][restoreAttempts++])
}
const networkChanged = () => {
  clearTimeout(networkTimer)
  networkTimer = setTimeout(() => {
    if (!foreground || manualDisconnect || recovery.blocked) return
    if (!connected.value) {
      if (
        !invitationText.value &&
        !busy.value &&
        !advancedConnection.value &&
        durable.value.connection
      )
        void reconnectSaved(true)
      return
    }
    recovery.kick(Date.now())
    void checkLink()
  }, 600)
}
let manualDisconnect = savedConnection.auto === false
const transferTarget = ref(''),
  transferCode = ref(''),
  transferBusy = ref(false),
  transferProgress = ref(''),
  pushStatus = ref('')
const syncPush = createPushRegistration(
  () =>
    connected.value && remoteMode.value && globalThis.BigDogNative?.pushState ? remoteServer : null,
  () => JSON.parse(globalThis.BigDogNative.pushState()).endpoint,
  (status) => {
    pushStatus.value = {
      registered: '推送服务已连接。',
      unregistered: '设备当前没有可用的推送地址。',
      failed: '推送登记未完成，将自动重试。可在自部署服务中查看允许的推送地址。',
    }[status]
  },
)
function openLicenses() {
  if (globalThis.BigDogNative?.showNotices) globalThis.BigDogNative.showNotices()
  else aboutOpen.value = true
}
async function enablePush() {
  if (!globalThis.BigDogNative) {
    pushStatus.value = '请使用 Android 独立应用启用推送。'
    return
  }
  globalThis.BigDogNative.notificationPermission()
  const state = JSON.parse(globalThis.BigDogNative.pushState())
  if (!state.distributors?.length) {
    pushStatus.value = '需要先安装并配置 UnifiedPush 分发器，例如连接自部署服务器的 ntfy。'
    return
  }
  globalThis.BigDogNative.registerPush()
  pushStatus.value = '请完成系统中的推送服务选择。'
}
async function transferSession() {
  if (!selected.value || !remoteServer || !transferTarget.value || transferBusy.value) return
  const sid = selected.value.id,
    target = transferTarget.value,
    source = chosenRemote.value,
    sourceHost = client.hostId
  const confirmed = await new Promise((resolve) =>
    uni.showModal({
      title: '迁移到另一台电脑',
      content:
        '仅迁移没有未完成任务的会话。对话、记忆和已保存成果将一同复制，原电脑保留归档副本并停止执行。',
      success: (r) => resolve(r.confirm),
      fail: () => resolve(false),
    }),
  )
  if (!confirmed) return
  transferBusy.value = true
  transferProgress.value = '正在确认目标电脑…'
  error.value = ''
  clearInterval(timer)
  selectionEpoch++
  resetRefresh()
  const id = `${sourceHost}|${sid}|${target}`
  durable.value.handoffs ??= {}
  const stage = (durable.value.handoffs[id] ??= { requestId: newRequestId(), target })
  durable.save()
  async function switchHost(hostId, code = '') {
    client.disconnect()
    await remoteLink?.close()
    remoteLink = undefined
    remoteLink = await connectWithRoute(connectRemoteHost, remoteServer, hostId, relayOnly.value)
    client.request = remoteLink.request
    if (code.trim()) await client.pair(remoteLink.base, code, deviceName.value)
    else await client.resume(remoteLink.base)
  }
  try {
    // The upstream coordinator permits one active client link. Authenticate the
    // target, collect the bounded source bundle, then reconnect to upload it.
    await switchHost(target, transferCode.value)
    transferCode.value = ''
    if (!stage.uploaded) {
      await switchHost(source)
      const manifest = await client.rpc('handoff.prepare', {
        sessionId: sid,
        target,
        requestId: stage.requestId,
      })
      if (!Number.isSafeInteger(manifest.bytes) || manifest.bytes > 32 * 1024 * 1024)
        throw new Error('HANDOFF_TOO_LARGE')
      stage.manifest = manifest
      durable.save()
      const chunks = []
      let offset = 0
      while (manifest.state !== 'completed' && offset < manifest.bytes) {
        const chunk = await client.rpc('handoff.read', {
          sessionId: sid,
          ticket: manifest.ticket,
          offset,
        })
        if (chunk.nextOffset <= offset || chunk.nextOffset > manifest.bytes)
          throw new Error('HANDOFF_OFFSET')
        chunks.push({ offset, base64: chunk.base64 })
        offset = chunk.nextOffset
        transferProgress.value = `正在读取会话与成果 ${Math.round((100 * offset) / manifest.bytes)}%`
      }
      await switchHost(target)
      for (const chunk of chunks) {
        await client.rpc('handoff.upload', { manifest, ...chunk })
        transferProgress.value = '正在传送会话与成果…'
      }
      stage.uploaded = true
      durable.save()
    }
    const result = await client.rpc('handoff.accept', { manifest: stage.manifest })
    stage.completed = true
    stage.sessionId = result.sessionId
    chosenRemote.value = target
    durable.value.connection.chosenRemote = target
    durable.save()
    await refreshSessions()
    openSession(
      sessions.value.find((item) => item.id === result.sessionId) || {
        id: result.sessionId,
        title: '已迁移对话',
        kind: 'workspace',
      },
    )
    transferProgress.value = '迁移完成，执行主机已切换。'
    transferTarget.value = ''
    notice.value = `已迁移至${hostName.value}，原对话和成果已保留。`
  } catch (reason) {
    setError(reason)
    transferProgress.value = '交接尚未完成，可重试继续；准备完成后原电脑会保持保护状态。'
    await switchHost(source).catch(() => {})
  } finally {
    transferBusy.value = false
    startPolling()
  }
}
async function discoverRemote(restoring = false) {
  if (busy.value) return
  busy.value = true
  error.value = ''
  try {
    const host = serverAddress.value.trim()
    if (host && !host.includes('://')) serverAddress.value = 'https://' + host
    remoteServer = await openRemoteServer(
      serverAddress.value,
      remoteAccount.value,
      remotePassword.value,
      deviceName.value,
    )
    remotePassword.value = ''
    remoteDevices.value = remoteServer.devices.filter(
      (d) => d.role === 'host' || d.role === undefined,
    )
    if (restoring !== true && remoteDevices.value.length === 1)
      chosenRemote.value = remoteDevices.value[0].deviceId
    if (restoring === true && !remoteDevices.value.some((d) => d.deviceId === chosenRemote.value))
      throw new Error('DEVICE_REVOKED')
    return true
  } catch (reason) {
    if (restoring === true) retrySaved(reason)
    onPairError(reason)
    return false
  } finally {
    busy.value = false
  }
}
async function reconnectSaved(automatic = false) {
  if (busy.value || (automatic === true && (manualDisconnect || !foreground))) return
  if (automatic !== true) resetRestore()
  manualDisconnect = false
  const saved = durable.value.connection
  if (saved) {
    serverAddress.value = saved.serverAddress || ''
    chosenRemote.value = saved.chosenRemote || ''
    remoteMode.value = !!saved.remoteMode
    remoteAccount.value = saved.remoteAccount || ''
    remotePassword.value = ''
    relayOnly.value = !!saved.relayOnly
    address.value = saved.address || address.value
    wifiPair.value = saved.wifi || null
    pairingCode.value = ''
  }
  if (remoteMode.value && !(await discoverRemote(true))) return
  await connect()
}
function replaceInvitation() {
  redeemedTicket = ''
  pairingCode.value = ''
  scannedInvitation.value = null
  invitationText.value = ''
  error.value = ''
}
const connected = ref(false),
  screen = ref('connect'),
  busy = ref(false),
  sending = ref(false)
const address = ref(savedConnection.address || 'http://127.0.0.1:48219'),
  pairingCode = ref(''),
  deviceName = ref(savedConnection.deviceName || '大狗手机')
const error = ref(''),
  notice = ref(''),
  sessions = ref([]),
  selected = ref(null)
const messages = ref([]),
  tasks = ref([]),
  artifacts = ref([]),
  records = ref([])
const drawerOpen = ref(false),
  settingsOpen = ref(false),
  showTaskPanel = ref(false),
  aboutOpen = ref(false)
const preferenceStorage = mobileStorage()
let savedPreferences = {}
try {
  savedPreferences = JSON.parse(preferenceStorage.get('bigdog.mobile.appearance.v1') || '{}') || {}
} catch {}
const theme = ref(
  ['system', 'light', 'dark'].includes(savedPreferences.theme) ? savedPreferences.theme : 'system',
)
const largeText = ref(savedPreferences.largeText === true)
const systemTheme = globalThis.matchMedia?.('(prefers-color-scheme: dark)')
function updateNativeAppearance() {
  globalThis.BigDogNative?.appearance?.(
    theme.value === 'dark' || (theme.value === 'system' && systemTheme?.matches) ? 'dark' : 'light',
  )
}
watch(theme, updateNativeAppearance, { immediate: true })
systemTheme?.addEventListener?.('change', updateNativeAppearance)
watch([theme, largeText], () => {
  try {
    preferenceStorage.set(
      'bigdog.mobile.appearance.v1',
      JSON.stringify({ theme: theme.value, largeText: largeText.value }),
    )
  } catch {
    error.value = '外观已应用，但本机未能保存，下次启动将恢复默认。'
  }
})
function openSettings() {
  drawerOpen.value = false
  settingsOpen.value = true
}
function openDrawer() {
  drawerOpen.value = true
  void refreshSessions()
}
function openTasks() {
  showTaskPanel.value = true
  void refreshChat()
}
async function syncBot(force = false) {
  if (probing || !connected.value || !hostOnline.value) return
  const owner = botClient.owner()
  probing = true
  try {
    if (force || probedOwner !== owner) {
      const cap = await client.rpc('capabilities')
      if (owner !== botClient.owner() || !connected.value) return
      probedOwner = owner
      capabilities(cap)
      supportsBoard = supportsBotBoard(cap)
      if (!supportsBoard) {
        botAvailable.value = false
        botPanel.value = false
        botHomes.value = []
        return
      }
    }
    if (!supportsBoard) return
    const homes = await botClient.homes()
    if (owner !== botClient.owner() || !connected.value) return
    botAvailable.value = homes !== null
    if (!homes) {
      botHomes.value = []
      botPanel.value = false
      botHome.value = null
      return
    }
    await botClient.recover().catch(() => {})
    if (owner !== botClient.owner() || !connected.value) return
    botHomes.value = homes.map((h) => ({
      ...h,
      label: h.workspaceName || h.title + ' · ' + h.projectId,
    }))
    const native = globalThis.BigDogNative
    if (native?.notifyTask)
      for (const h of homes)
        botClient.signal(h, (n) =>
          native.notifyTask('bot-' + n.id, '大狗 Bot', '有新的待办或通知，打开手机协作查看。'),
        )
    if (homes.length && native?.takeBotNotice?.()) {
      const latest = [...homes]
        .filter((h) => h.latest)
        .sort((a, b) => b.latest.at - a.latest.at || b.latest.sequence - a.latest.sequence)[0]
      await openBot('notices', latest || homes[0])
    }
    if (botPanel.value) void botView.value?.refresh(true)
  } catch (e) {
    if (owner === botClient.owner() && connected.value && e?.code === 'METHOD_NOT_SUPPORTED') {
      supportsBoard = false
      botAvailable.value = false
      botPanel.value = false
      botHomes.value = []
      probedOwner = owner
    }
  } finally {
    probing = false
  }
}
async function openBot(initial = 'board', explicitHome) {
  const owner = botClient.owner()
  try {
    const known =
      explicitHome ||
      botHomes.value.find((h) => h.sessionId === selected.value?.id) ||
      botHomes.value.find((h) => h.sessionId === botClient.lastHome()?.sessionId) ||
      botHomes.value[0]
    const next = hostOnline.value ? await botClient.open(known) : botClient.lastHome()
    if (!connected.value || owner !== botClient.owner()) return
    if (!next) {
      error.value = '电脑上线后即可打开 Bot 看板。'
      return
    }
    if (
      botPanel.value &&
      botHome.value?.sessionId === next.sessionId &&
      botInitial.value === initial
    )
      botView.value?.openTab(initial)
    botHome.value = next
    botInitial.value = initial
    botPanel.value = true
    drawerOpen.value = false
    error.value = ''
  } catch (e) {
    if (owner === botClient.owner()) error.value = botError(e)
  }
}
async function openBotSession(target) {
  const owner = botClient.owner()
  try {
    const s =
      sessions.value.find((v) => v.id === target.sessionId) ||
      (await client.rpc('sessions.get', { sessionId: target.sessionId })).session
    if (!connected.value || owner !== botClient.owner() || s?.id !== target.sessionId) return
    botPanel.value = false
    openSession({ ...s, canSend: s.kind !== 'file' })
    if (target.files) tab.value = 'files'
  } catch (e) {
    if (owner === botClient.owner()) error.value = botError(e)
  }
}
function chooseTask(id) {
  selectedTaskId.value = id
  showTaskList.value = false
}
function showTaskResults() {
  showTaskPanel.value = false
  showFiles()
}
const tab = ref('chat'),
  draft = ref(''),
  scrollAnchor = ref(''),
  previewText = ref(''),
  previewName = ref('')
const chatScrollTop = ref(0),
  previewHint = ref(''),
  hasNewMessages = ref(false)
const chatAtBottom = ref(true)
let scrollMeasurement = 0
function onChatScroll(event) {
  chatScrollTop.value = event.detail.scrollTop
  const measure = ++scrollMeasurement,
    epoch = selectionEpoch
  const { scrollTop, scrollHeight } = event.detail
  uni
    .createSelectorQuery()
    .select('.message-scroller')
    .boundingClientRect((box) => {
      if (
        box?.height &&
        measure === scrollMeasurement &&
        epoch === selectionEpoch &&
        tab.value === 'chat'
      )
        chatAtBottom.value = scrollHeight - scrollTop - box.height < 80
    })
    .exec()
}
const previewImage = ref(''),
  webDocument = ref(null),
  pdfContent = ref(''),
  pdfPage = ref(0),
  pdfPages = ref(0)
const imageArtifactId = ref(''),
  imageZoom = ref(1),
  imageRotation = ref(0)
const imageArtifacts = computed(() =>
  artifacts.value.filter((artifact) => artifactCapability(artifact).preview === 'image'),
)
const imagePosition = computed(() =>
  imageArtifacts.value.findIndex((artifact) => artifact.id === imageArtifactId.value),
)
function imageScale(delta) {
  imageZoom.value = Math.max(0.5, Math.min(4, imageZoom.value + delta))
}
function imageRotate() {
  imageRotation.value = (imageRotation.value + 90) % 360
}
function moveImage(delta) {
  const next = imageArtifacts.value[imagePosition.value + delta]
  if (next) void openArtifact(next)
}
const fileSearch = ref(''),
  fileType = ref('all'),
  fileProgress = ref(0),
  downloadProgress = ref(0)
const fileChoices = computed(() =>
  fileGroups.filter(
    ([key]) => key === 'all' || artifacts.value.some((file) => fileGroup(file.name) === key),
  ),
)
const displayedFiles = computed(() =>
  visibleFiles(artifacts.value, fileType.value, fileSearch.value),
)
const currentFile = ref(null),
  savingId = ref(''),
  plainView = ref(false)
const uploadSupported = ref(false),
  pendingFiles = ref([]),
  uploadProgress = ref(0)
const extension = computed(() => currentFile.value?.name?.split('.').pop()?.toLowerCase() || '')
const tabular = computed(() =>
  ['csv', 'tsv'].includes(extension.value) && !plainView.value
    ? tablePreview(previewText.value, extension.value === 'tsv' ? '\t' : ',')
    : null,
)
const formattedText = computed(() =>
  ['md', 'markdown', 'json', 'csv', 'tsv'].includes(extension.value),
)
const jsonText = computed(() => {
  if (extension.value !== 'json' || plainView.value || previewText.value.length > 512000)
    return previewText.value
  try {
    return JSON.stringify(JSON.parse(previewText.value), null, 2)
  } catch {
    return previewText.value
  }
})
function mobileFileCapability(artifact) {
  const cap = artifactCapability(artifact)
  if (['csv', 'tsv'].includes(cap.kind)) return '表格预览'
  if (cap.kind === 'html') return '源码预览'
  if (cap.kind === 'md') return 'Markdown'
  return cap.preview === 'metadata'
    ? '文件信息'
    : cap.preview === 'image'
      ? '图片'
      : cap.parser === 'plain'
        ? '文本'
        : '文档预览'
}
function chooseFiles() {
  if (!uploadSupported.value || sending.value || readOnly.value || !selected.value) return
  const id = selected.value.id,
    epoch = selectionEpoch
  const input = document.createElement('input')
  input.type = 'file'
  input.multiple = true
  input.accept =
    '.doc,.dot,.xls,.xlsb,.ppt,.odt,.ott,.ods,.ots,.odp,.otp,.hwp,.hwpx,.docx,.xlsx,.xlsm,.pptx,.pdf,.md,.markdown,.html,.htm,.txt,.json,.csv,.tsv,.png,.jpg,.jpeg,.webp,.gif,.bmp'
  input.style.display = 'none'
  document.body.appendChild(input)
  const remove = () => input.remove()
  input.oncancel = remove
  input.onchange = () => {
    try {
      if (!isCurrent(id, epoch)) return
      const list = [...pendingFiles.value]
      for (const f of input.files || [])
        if (
          !list.some(
            (v) => v.name === f.name && v.size === f.size && v.lastModified === f.lastModified,
          )
        )
          list.push(f)
      checkSelection(list)
      pendingFiles.value = list
      error.value = ''
    } catch (e) {
      setError(e)
    } finally {
      remove()
    }
  }
  input.click()
}
const uploading = ref(false),
  saveInProgress = ref(false)
let uploadCancelled = false,
  downloadCancelled = false
function cancelFileTransfer() {
  if (uploading.value) uploadCancelled = true
  if (saveInProgress.value) downloadCancelled = true
}
async function saveOriginal(artifact) {
  if (savingId.value || !selected.value || !artifact) return
  const sid = selected.value.id,
    epoch = selectionEpoch
  savingId.value = artifact.id
  downloadProgress.value = 0
  downloadCancelled = false
  saveInProgress.value = true
  const current = () => !downloadCancelled && isCurrent(sid, epoch)
  const sink = nativeDownloadSink(
    globalThis.BigDogNative,
    JSON.stringify([client.hostId, client.deviceId, sid, artifact.id]),
    artifact,
  )
  try {
    const bytes = await client.readArtifact(
      sid,
      artifact,
      (p) => {
        downloadProgress.value = p
      },
      { sink, current },
    )
    if (!current()) {
      sink?.cancel()
      return
    }
    saveInProgress.value = false
    const ok = sink ? await sink.finish() : await downloadFile(artifact, bytes)
    if (ok && isCurrent(sid, epoch)) {
      uni.showToast({
        title: globalThis.BigDogNative ? '已保存原文件' : '已开始下载',
        icon: 'none',
      })
    }
  } catch (reason) {
    if (downloadCancelled || reason?.code === 'INVALID_ARTIFACT' || !isCurrent(sid, epoch))
      sink?.cancel()
    if (isCurrent(sid, epoch) && !downloadCancelled) {
      requestRecovery(reason)
      if (sink && canQueueOffline(reason)) error.value = '下载中断，连接恢复后再次点保存可继续。'
      else setError(reason)
    }
  } finally {
    saveInProgress.value = false
    savingId.value = ''
  }
}
async function turnPdf(delta) {
  try {
    const page = pdfPage.value + delta
    const result = JSON.parse(
      globalThis.BigDogNative.pdfPage(
        pdfContent.value,
        page,
        Math.min(2000, Math.round(1100 * Math.max(1, imageZoom.value))),
      ),
    )
    if (result.error) throw new Error(result.error)
    pdfPage.value = page
    pdfPages.value = result.pages
    previewImage.value = result.image
    return true
  } catch (reason) {
    setError(reason)
    return false
  }
}
const loadingChat = ref(false),
  downloadingId = ref(''),
  acceptedTaskId = ref('')
const historyMore = ref(false)
const syncError = ref(''),
  resultsError = ref(''),
  tasksAvailable = ref(true)
let selectionEpoch = 0,
  catalogEpoch = 0,
  catalogLoading = false,
  pollingKey = '',
  timer,
  pendingCreate
let flushing = false
let syncingReceipts = false
const delivered = ref([])
const decisionBusy = ref(false),
  decisionText = ref('')
const queueItems = ref(durable.list())
const queuedCount = computed(
  () => queueItems.value.filter((item) => item.status !== 'blocked').length,
)
const blockedCount = computed(
  () => queueItems.value.filter((item) => item.status === 'blocked').length,
)
const showOutbox = ref(false),
  showTaskList = ref(false),
  showTransfer = ref(false)
const selectedTaskId = ref(''),
  hostOnline = ref(false)
const hostName = computed(() =>
  remoteMode.value
    ? remoteDevices.value.find((device) => device.deviceId === chosenRemote.value)?.name ||
      '已配对电脑'
    : wifiPair.value?.name || address.value,
)
const pendingDraft = computed(() => {
  if (!selected.value) return undefined
  return queueItems.value.find(
    (item) =>
      item.key === keyFor(selected.value.id) &&
      item.text === draft.value.trim() &&
      (item.envelope || item.attachmentIds?.length) &&
      item.status !== 'blocked',
  )
})
const readOnly = computed(
  () => selected.value?.kind === 'file' || selected.value?.canSend === false,
)
const attentionSessions = computed(() => sessions.value.filter((session) => session.attention))
const predecessor = computed(() => pendingPredecessor(activeTask.value, tasks.value))
const taskChoices = computed(() =>
  [activeTask.value, ...tasks.value]
    .filter((task, index, all) => task && all.findIndex((item) => item?.id === task.id) === index)
    .slice(0, 100),
)
const selectedTitle = computed(() => selected.value?.title || '对话')
const activeTask = computed(() => selectTask(tasks.value, selectedTaskId.value))
const taskStep = computed(() => {
  const task = activeTask.value
  if (!task || !activeState(task.state)) return ''
  const steps = task.steps || []
  const active = [...steps]
    .reverse()
    .find((step) => ['running', 'started', 'prepared', 'executing'].includes(step.state))
  const done = steps.filter((step) =>
    ['completed', 'verified', 'applied'].includes(step.state),
  ).length
  return active?.label || (done ? '已完成 ' + done + ' 步' : '')
})
const taskLabel = computed(() =>
  !tasksAvailable.value ? '任务状态暂不可用' : taskStateLabel(activeTask.value, records.value),
)
const composerNotice = computed(() =>
  pendingDraft.value
    ? pendingDraft.value.attachmentIds?.length
      ? '正在核对电脑是否接收附件，请勿重复提交。'
      : pendingDraft.value.status === 'server-queued'
        ? '已保存到服务器，等待电脑接收，无需再次发送。'
        : '已保存在手机，正在核对服务器接收状态，无需重复发送。'
    : !tasksAvailable.value && acceptedTaskId.value
      ? '连接中断，等待同步任务状态。'
      : noticeForAcceptedTask(
          tasksAvailable.value && acceptedTaskId.value
            ? tasks.value.find((task) => task.id === acceptedTaskId.value)
            : undefined,
          notice.value,
        ),
)
const keyFor = (id) => `${client.hostId || client.base}|${id}`
const isCurrent = (id, epoch) =>
  connected.value && selected.value?.id === id && selectionEpoch === epoch

function setError(reason) {
  error.value = userError(reason)
}
function updateOutbox() {
  queueItems.value = durable.list().map((item) => ({ ...item }))
}
function outboxSession(item) {
  const hostId = item.key.slice(0, item.key.indexOf('|'))
  const sid = item.key.slice(item.key.indexOf('|') + 1)
  const session = durable.value.catalogs[hostId]?.find((s) => s.id === sid)
  const savedAddress =
    Object.entries(durable.value.hosts).find(([, identity]) => identity.hostId === hostId)?.[0] ||
    ''
  const remoteId = /^https:\/\/(.+)\.bigdog\.invalid$/.exec(savedAddress)?.[1]
  const name = remoteDevices.value.find((device) => device.deviceId === remoteId)?.name
  return `${session?.title || '原会话'} · ${name || (hostId === client.hostId ? hostName.value : '另一台已配对电脑')}`
}
function returnDraft(item) {
  if (item.status !== 'blocked' || item.envelope) return
  try {
    ledger.returnToDraft(item.key, item.requestId)
    if (selected.value && item.key === keyFor(selected.value.id)) draft.value = ledger.get(item.key)
    updateOutbox()
  } catch (reason) {
    setError(reason)
  }
}
function continueTask() {
  if (!activeTask.value || readOnly.value) return
  if (!draft.value.trim()) {
    draft.value = `继续这项尚未完成的任务：${taskTitle(activeTask.value)}。请先说明剩余事项，涉及写入仍逐次确认。`
    ledger.set(keyFor(selected.value.id), draft.value)
  }
  tab.value = 'chat'
  showTaskPanel.value = false
  void bottom()
}
async function bottom() {
  hasNewMessages.value = false
  chatAtBottom.value = true
  scrollAnchor.value = ''
  await nextTick()
  scrollAnchor.value = 'message-bottom'
}
function saveDraft(event) {
  draft.value = event.detail.value
  if (selected.value) ledger.edit(keyFor(selected.value.id), draft.value, setError)
}
async function connect() {
  if (busy.value) return
  busy.value = true
  error.value = ''
  notice.value = ''
  try {
    connectionEpoch++
    recovery.reset()
    hostOnline.value = false
    const connectStarted = Date.now()
    manualDisconnect = false
    let target = address.value
    if (remoteMode.value) {
      if (!remoteServer || !chosenRemote.value) throw new Error('REMOTE_HOST_REQUIRED')
      await remoteLink?.close()
      target = `https://${chosenRemote.value}.bigdog.invalid`
      try {
        remoteLink = await connectWithRoute(
          connectRemoteHost,
          remoteServer,
          chosenRemote.value,
          relayOnly.value,
        )
        client.request = remoteLink.request
        routeLabel.value = remoteLink.stats()?.mode || '加密连接'
      } catch (reason) {
        const remembered = durable.host(target)
        if (!remembered || pairingCode.value.trim() || !connectionFailure(reason)) throw reason
        client.disconnect()
        client.base = target
        client.hostId = remembered.hostId
        client.deviceId = remembered.deviceId
        botHomes.value = []
        botAvailable.value = !!botClient.lastHome()
        probedOwner = ''
        client.request = async () => {
          throw new Error('HOST_OFFLINE')
        }
        connected.value = true
        screen.value = 'sessions'
        sessions.value = durable.value.catalogs[client.hostId] || []
        notice.value = '电脑暂时离线，待发请求会加密保存在服务器，电脑上线后处理。'
        return
      }
    } else {
      remoteServer = undefined
      const lan = wifiPair.value
      if (lan?.server !== target) wifiPair.value = null
      client.request =
        lan && lan.server === target
          ? (options) => uniRequest({ ...options, lanCertificate: lan.certificate })
          : uniRequest
    }
    if (pairingCode.value.trim()) {
      try {
        await client.pair(
          target,
          pairingCode.value,
          deviceName.value,
          !remoteMode.value ? wifiPair.value?.host : undefined,
        )
      } catch (reason) {
        if (reason?.code !== 'PAIRING_USED') throw reason
        // A lost pairing response must be recovered with the same persistent device key.
        await client.resume(target)
      }
    } else await client.resume(target)
    if (!remoteMode.value && wifiPair.value && client.hostId !== wifiPair.value.host) {
      client.disconnect()
      throw new Error('HOST_IDENTITY_CHANGED')
    }
    resetRestore()
    linkState('已验证电脑连接', Date.now() - connectStarted)
    hostOnline.value = true
    connected.value = true
    delivered.value = remoteServer
      ? recentReceipts(durable.value.receipts, remoteServer.api.baseUrl, chosenRemote.value)
      : []
    durable.value.connection = {
      wifi: !remoteMode.value ? wifiPair.value : null,
      hostName: hostName.value,
      remoteMode: remoteMode.value,
      relayOnly: relayOnly.value,
      serverAddress: serverAddress.value,
      remoteAccount: remoteAccount.value,
      chosenRemote: chosenRemote.value,
      address: address.value,
      deviceName: deviceName.value,
    }
    durable.save()
    pairingCode.value = ''
    if (probedOwner !== botClient.owner()) {
      botPanel.value = false
      botHome.value = null
      botHomes.value = []
      botAvailable.value = false
    }
    screen.value = 'sessions'
    pendingCreate = undefined
    await refreshSessions()
    void syncBot(true)
    void syncPush()
    void flushOutbox()
  } catch (reason) {
    await remoteLink?.close().catch(() => {})
    remoteLink = undefined
    onPairError(reason)
  } finally {
    busy.value = false
  }
}
function disconnect() {
  connectionEpoch++
  resetRestore()
  manualDisconnect = true
  cancelFileTransfer()
  recovery.reset()
  if (durable.value.connection) {
    durable.value.connection.auto = false
    try {
      durable.save()
    } catch (e) {
      setError(e)
    }
  }
  clearTimeout(networkTimer)
  connectingAgain.value = false
  flags = {}
  uploadSupported.value = false
  pendingFiles.value = []
  pushStatus.value = ''
  botPanel.value = false
  botHomes.value = []
  botAvailable.value = false
  botHome.value = null
  probedOwner = ''
  settingsOpen.value = false
  drawerOpen.value = false
  showTaskPanel.value = false
  showOutbox.value = false
  if (selected.value) ledger.set(keyFor(selected.value.id), draft.value)
  client.disconnect()
  void remoteLink?.close()
  remoteLink = undefined
  syncError.value = ''
  resultsError.value = ''
  connected.value = false
  delivered.value = []
  hostOnline.value = false
  selectionEpoch++
  resetRefresh()
  catalogEpoch++
  catalogLoading = false
  selected.value = null
  currentFile.value = null
  sessions.value = []
  sessionTotal.value = 0
  loadingSessions.value = false
  messages.value = []
  tasks.value = []
  artifacts.value = []
  records.value = []
  screen.value = 'connect'
  error.value = ''
  notice.value = ''
  acceptedTaskId.value = ''
  previewText.value = ''
  pendingCreate = undefined
}
const sessionTotal = ref(0)
const loadingSessions = ref(false)
async function refreshSessions(more = false) {
  if (catalogLoading || !connected.value) return
  catalogLoading = true
  const epoch = ++catalogEpoch
  const previousTotal = sessionTotal.value
  const offset = more === true ? sessions.value.length : 0
  loadingSessions.value = more === true
  try {
    const result = await client.rpc('sessions.list', { state: 'active', offset, limit: 100 })
    if (!connected.value || epoch !== catalogEpoch) return
    const page = Array.isArray(result?.sessions) ? result.sessions : []
    sessionTotal.value = Number.isSafeInteger(result?.total) ? result.total : page.length
    // Do not collapse pages on a background refresh. Replace the first page and
    // retain older rows only while the catalog size and boundary still match.
    if (offset) {
      const seen = new Set(sessions.value.map((row) => row.id))
      sessions.value = [...sessions.value, ...page.filter((row) => !seen.has(row.id))]
      if (sessions.value.length === offset) sessionTotal.value = offset
    } else {
      const keepOlder =
        page.length === 100 &&
        sessions.value.length > 100 &&
        previousTotal === sessionTotal.value &&
        sessions.value.length <= sessionTotal.value &&
        sessions.value[99]?.id === page[99]?.id
      sessions.value = keepOlder ? [...page, ...sessions.value.slice(100)] : page
    }
    if (selected.value)
      selected.value =
        sessions.value.find((item) => item.id === selected.value.id) || selected.value
    durable.rememberView(
      'catalogs',
      client.hostId,
      page.length && !offset ? page : sessions.value.slice(0, 100),
    )
    syncError.value = ''
    hostOnline.value = true
  } catch (reason) {
    if (connected.value && epoch === catalogEpoch) requestRecovery(reason)
    if (connected.value && epoch === catalogEpoch && screen.value === 'sessions')
      syncError.value = userError(reason)
  } finally {
    if (epoch === catalogEpoch) {
      catalogLoading = false
      loadingSessions.value = false
    }
  }
}
async function createSession() {
  if (busy.value) return
  busy.value = true
  error.value = ''
  pendingCreate ??= {
    kind: 'create',
    requestId: newRequestId(),
    title: '新对话',
    projectId: 'default',
  }
  try {
    const result = await client.rpc('sessions.command', pendingCreate)
    if (!connected.value || transferBusy.value) return
    void flushOutbox()
    routeLabel.value = remoteLink?.stats()?.mode || ''
    pendingCreate = undefined
    await refreshSessions()
    openSession(
      sessions.value.find((s) => s.id === result.sessionId) || {
        id: result.sessionId,
        title: '新对话',
        kind: 'workspace',
      },
    )
  } catch (reason) {
    setError(reason)
  } finally {
    busy.value = false
  }
}
function openSession(session) {
  drawerOpen.value = false
  settingsOpen.value = false
  showTaskPanel.value = false
  if (selected.value) ledger.set(keyFor(selected.value.id), draft.value)
  selectionEpoch++
  resetRefresh()
  selected.value = session
  fileSearch.value = ''
  fileType.value = 'all'
  pendingFiles.value = []
  currentFile.value = null
  selectedTaskId.value = ''
  showTaskList.value = false
  showTransfer.value = false
  screen.value = 'conversation'
  tab.value = 'chat'
  draft.value = ledger.get(keyFor(session.id))
  chatScrollTop.value = 0
  chatAtBottom.value = true
  scrollAnchor.value = ''
  messages.value = durable.value.history[keyFor(session.id)] || []
  hasNewMessages.value = false
  tasks.value = []
  artifacts.value = []
  records.value = []
  error.value = ''
  notice.value = ''
  acceptedTaskId.value = ''
  loadingChat.value = true
  historyMore.value = false
  syncError.value = ''
  resultsError.value = ''
  tasksAvailable.value = true
  void refreshChat(true)
}
function openAttentionSession(session) {
  openSession(session)
  showTaskPanel.value = true
}
function back() {
  if (botPanel.value) {
    botPanel.value = false
    return
  }
  if (aboutOpen.value) {
    aboutOpen.value = false
    return
  }
  if (showTaskPanel.value) {
    showTaskPanel.value = false
    return
  }
  if (showOutbox.value) {
    showOutbox.value = false
    return
  }
  if (drawerOpen.value) {
    drawerOpen.value = false
    return
  }
  if (settingsOpen.value) {
    settingsOpen.value = false
    return
  }
  if (screen.value === 'preview') {
    currentFile.value = null
    previewImage.value = ''
    pdfContent.value = ''
    previewText.value = ''
    webDocument.value = null
    screen.value = 'conversation'
    return
  }
  if (selected.value) ledger.set(keyFor(selected.value.id), draft.value)
  selectionEpoch++
  resetRefresh()
  screen.value = 'sessions'
  selected.value = null
  error.value = ''
  notice.value = ''
  acceptedTaskId.value = ''
  void refreshSessions()
}
function showFiles() {
  tab.value = 'files'
  void refreshChat()
}
function showConversationUpdates() {
  screen.value = 'conversation'
  tab.value = 'chat'
  selectedTaskId.value = ''
  if (activeTask.value?.state === 'waiting_user') showTaskPanel.value = true
  else void bottom()
}
const activeWork = computed(
  () =>
    tasks.value.some((t) => activeState(t.state)) ||
    (!!acceptedTaskId.value && !tasks.value.some((t) => t.id === acceptedTaskId.value)),
)
const lightMode = ref(uni.getStorageSync('bigdog.mobile.light-sync') === '1')
function setLightMode(value) {
  lightMode.value = value
  uni.setStorageSync('bigdog.mobile.light-sync', value ? '1' : '0')
  pollDue = 0
}
const loadingOlder = ref(false)
const taskNotices = ref([])
const noticeBusy = ref('')
let currentSync,
  pollDue = 0,
  pendingRead = false,
  noticeTurn = 0
let flags = {}
function resetRefresh() {
  currentSync = null
  pendingRead = false
  pollDue = 0
  pollingKey = ''
  loadingOlder.value = false
  taskNotices.value = []
  noticeTurn++
}
function capabilities(cap) {
  const methods = new Set(cap?.methods || [])
  flags = {
    poll: methods.has('events.poll'),
    probe: cap?.changeProbe === true,
    incremental: cap?.incrementalHistory === true,
    notices: methods.has('notices.list') && methods.has('notices.ack'),
  }
  uploadSupported.value = methods.has('attachments.put')
}
const isUnread = (task) =>
  taskNotices.value.some((n) => n.taskId === task.id && n.revision === task.revision)
function setUnread(id, unread) {
  const row = sessions.value.find((t) => t.id === id)
  if (row) row.unread = unread
  if (selected.value?.id === id) selected.value.unread = unread
}
async function loadNotices(id, epoch) {
  if (!flags.notices || !isCurrent(id, epoch) || !hostOnline.value) return
  const turn = ++noticeTurn
  try {
    const result = await client.rpc('notices.list', { sessionId: id })
    if (turn !== noticeTurn || !isCurrent(id, epoch)) return
    taskNotices.value = Array.isArray(result?.notices) ? result.notices : []
    setUnread(id, !!taskNotices.value.length)
  } catch (e) {
    if (turn === noticeTurn && e?.code === 'METHOD_NOT_SUPPORTED') flags.notices = false
  }
}
async function markTaskRead(task) {
  const item = taskNotices.value.find((n) => n.taskId === task.id && n.revision === task.revision)
  if (!item || noticeBusy.value || !selected.value) return
  const sessionId = selected.value.id,
    epoch = selectionEpoch
  noticeBusy.value = item.id
  noticeTurn++
  try {
    await client.rpc('notices.ack', { sessionId, noticeId: item.id })
    if (!isCurrent(sessionId, epoch)) return
    noticeTurn++
    taskNotices.value = taskNotices.value.filter((n) => n.id !== item.id)
    setUnread(sessionId, !!taskNotices.value.length)
    void refreshSessions()
  } catch (reason) {
    if (isCurrent(sessionId, epoch)) {
      setError(reason)
      void loadNotices(sessionId, epoch)
    }
  } finally {
    noticeBusy.value = ''
  }
}
function finishRead(key, epoch, id) {
  if (pollingKey !== key) return
  pollingKey = ''
  if (!isCurrent(id, epoch)) return
  loadingChat.value = false
  loadingOlder.value = false
  pollDue = Date.now() + nextSyncMs(activeWork.value, currentSync?.idle || 0, lightMode.value)
  if (pendingRead && foreground) {
    pendingRead = false
    void refreshChat()
  }
}
async function loadOlder() {
  const sync = currentSync
  if (!sync || !selected.value || loadingOlder.value || !historyMore.value || pollingKey) return
  const epoch = selectionEpoch,
    id = selected.value.id,
    key = `${epoch}:${id}`
  const request = sync.history.older(flags.incremental)
  if (!request || !hostOnline.value) return
  loadingOlder.value = true
  pollingKey = key
  const anchor = messages.value[0]?.id
  try {
    const page = await client.rpc('messages.history', { sessionId: id, ...request })
    if (!isCurrent(id, epoch) || currentSync !== sync) return
    sync.history.apply(page, request, true)
    scrollAnchor.value = ''
    messages.value = sync.history.messages
    historyMore.value = sync.history.more
    chatAtBottom.value = false
    await nextTick()
    if (anchor && isCurrent(id, epoch)) scrollAnchor.value = 'message-' + anchor
  } catch (e) {
    if (isCurrent(id, epoch)) {
      if (e?.message === 'HISTORY_MOVED') {
        pendingRead = true
        uni.showToast({ title: '对话有新内容，正在更新', icon: 'none' })
      } else syncError.value = userError(e)
    }
  } finally {
    finishRead(key, epoch, id)
  }
}
async function refreshChat(initial = false, periodic = false) {
  if (!connected.value || !selected.value || !['conversation', 'preview'].includes(screen.value))
    return
  const id = selected.value.id,
    epoch = selectionEpoch,
    key = `${epoch}:${id}`
  if (pollingKey === key) {
    if (!periodic) pendingRead = true
    return
  }
  if (!currentSync || currentSync.id !== id) currentSync = new SessionRefresh(id)
  const sync = currentSync
  pollingKey = key
  try {
    const result = await sync.read(
      (method, params) => client.rpc(method, params),
      { ...flags, poll: flags.poll && selected.value.kind !== 'file' },
      !periodic,
    )
    if (!isCurrent(id, epoch) || sync !== currentSync) return
    const { plan, history, tasks: taskRead, results: outcome } = result
    if (plan.messages && history.status === 'fulfilled') {
      const changed = sync.history.apply(history.value, result.request)
      const nextMessages = sync.history.messages
      const follow =
        initial === true ||
        (chatAtBottom.value &&
          screen.value === 'conversation' &&
          tab.value === 'chat' &&
          !settingsOpen.value)
      if (changed && initial !== true) hasNewMessages.value = !follow
      if (changed || initial === true || (messages.value.length && !nextMessages.length)) {
        messages.value = nextMessages
        if (
          ['新对话', '新会话', 'New conversation', 'New session'].includes(selected.value.title) &&
          nextMessages.some((m) => m.role === 'user')
        )
          void refreshSessions()
        durable.rememberView('history', keyFor(id), nextMessages.slice(-100))
        if (follow) void bottom()
      }
      historyMore.value = sync.history.more
    }
    if (plan.tasks) {
      tasksAvailable.value = taskRead.status === 'fulfilled'
      if (tasksAvailable.value) {
        tasks.value = taskRead.value?.tasks || []
        if (showTaskPanel.value || selected.value.unread || taskNotices.value.length)
          void loadNotices(id, epoch)
      }
    }
    if (plan.results) {
      if (outcome.status === 'fulfilled') {
        artifacts.value = outcome.value?.artifacts || []
        records.value = taskResultSummaries(outcome.value?.records || [])
        resultsError.value = ''
      } else resultsError.value = '成果暂时无法同步，请确认电脑连接后重试。'
    }
    const failed = [history, taskRead, outcome].find((r) => r.status === 'rejected')
    if (failed) throw failed.reason
    hostOnline.value = true
    syncError.value = ''
  } catch (reason) {
    if (!isCurrent(id, epoch) || sync !== currentSync) return
    sync.retryAll = true
    if (reason?.message === 'HISTORY_MOVED') pendingRead = true
    requestRecovery(reason)
    syncError.value = userError(reason)
  } finally {
    finishRead(key, epoch, id)
  }
}
async function send() {
  if (
    !selected.value ||
    readOnly.value ||
    sending.value ||
    pendingDraft.value ||
    !draft.value.trim()
  )
    return
  const id = selected.value.id,
    epoch = selectionEpoch,
    key = keyFor(id)
  let command
  if (pendingFiles.value.length && !hostOnline.value) {
    error.value = '电脑在线时才能发送附件，所选文件已保留。'
    return
  }
  sending.value = true
  uploadProgress.value = 0
  uploadCancelled = false
  uploading.value = !!pendingFiles.value.length
  try {
    ledger.flush()
    const ids = await sendFiles(
      pendingFiles.value,
      id,
      client,
      (p) => {
        uploadProgress.value = p
      },
      () => !uploadCancelled && isCurrent(id, epoch),
    )
    if (uploadCancelled || !isCurrent(id, epoch)) {
      sending.value = false
      return
    }
    ledger.set(key, draft.value)
    command = ledger.prepare(key, ids)
    pendingFiles.value = []
  } catch (reason) {
    sending.value = false
    if (isCurrent(id, epoch) && !uploadCancelled) {
      requestRecovery(reason)
      if (canQueueOffline(reason)) error.value = '附件上传中断，重连后再次发送可续传。'
      else setError(reason)
    }
    return
  } finally {
    uploading.value = false
  }
  acceptedTaskId.value = ''
  error.value = ''
  notice.value = '正在等待电脑接收…'
  try {
    if (command.expiresAt <= Date.now()) throw new Error('OUTBOX_EXPIRED')
    const receipt = await deliverCommand(client, id, command)
    ledger.acknowledge(key, command.requestId)
    if (!isCurrent(id, epoch)) return
    draft.value = ledger.get(key)
    selectedTaskId.value = ''
    acceptedTaskId.value = receipt.taskId
    notice.value = receipt.duplicate ? '电脑已接收这条请求。' : '电脑已接收，正在准备处理。'
    await refreshChat()
    void bottom()
  } catch (reason) {
    if (isCurrent(id, epoch)) {
      notice.value = ''
      requestRecovery(reason)
      if (
        canQueueOffline(reason) &&
        !command.attachmentIds?.length &&
        remoteMode.value &&
        remoteServer &&
        chosenRemote.value
      ) {
        try {
          await enqueueRemote(remoteServer, chosenRemote.value, id, command, durable)
          notice.value = '已加密保存到服务器，等待电脑接收。'
          error.value = ''
        } catch (queueError) {
          if (!canQueueOffline(queueError)) blockCommand(durable, command, queueError)
          setError(queueError)
        }
      } else {
        if (!canQueueOffline(reason)) blockCommand(durable, command, reason)
        setError(reason)
      }
    }
  } finally {
    sending.value = false
    updateOutbox()
  }
}
async function flushOutbox() {
  if (flushing || sending.value || !connected.value || !client.hostId) return
  flushing = true
  const hostId = client.hostId,
    remoteHost = chosenRemote.value
  try {
    for (const queued of durable.list()) {
      if (client.hostId !== hostId || transferBusy.value) break
      if (!queued.key.startsWith(`${hostId}|`) || queued.status === 'blocked') continue
      const sessionId = queued.key.slice(hostId.length + 1)
      try {
        if (queued.expiresAt <= Date.now()) throw new Error('OUTBOX_EXPIRED')
        if (sessions.value.find((item) => item.id === sessionId)?.kind === 'file')
          throw new Error('EDITOR_REQUIRED')
        const receipt = await deliverCommand(client, sessionId, queued)
        ledger.acknowledge(queued.key, queued.requestId)
        if (client.hostId === hostId && selected.value?.id === sessionId) {
          draft.value = ledger.get(queued.key)
          acceptedTaskId.value = receipt.taskId
          notice.value = '电脑已接收，正在同步任务状态。'
        }
      } catch (reason) {
        if (client.hostId !== hostId || reason?.code === 'STALE_CONNECTION') break
        if (!canQueueOffline(reason)) blockCommand(durable, queued, reason)
        else if (!queued.attachmentIds?.length && remoteMode.value && remoteServer && remoteHost) {
          try {
            await enqueueRemote(remoteServer, remoteHost, sessionId, queued, durable)
          } catch (queueError) {
            if (!canQueueOffline(queueError)) blockCommand(durable, queued, queueError)
          }
        }
      }
    }
  } finally {
    flushing = false
    updateOutbox()
    void syncRemoteReceipts()
  }
}
async function syncRemoteReceipts() {
  if (!remoteServer || syncingReceipts) return
  syncingReceipts = true
  const server = remoteServer,
    target = chosenRemote.value
  try {
    const result = await server.api.courier('receipts', { after: 0 })
    for (const receipt of result.items) {
      const queued = durable.value.queue[receipt.requestId]
      const key = `${server.api.baseUrl}|${receipt.id}`
      const previous = durable.value.receipts[key]
      durable.value.receipts[key] = {
        ...receipt,
        title: queued?.text?.slice(0, 100) || previous?.title || '大狗任务',
      }
      durable.save()
      if (matchesQueuedReceipt(queued, receipt, server.api.baseUrl) && receipt.taskId) {
        ledger.acknowledge(queued.key, receipt.requestId)
        if (
          remoteServer === server &&
          chosenRemote.value === receipt.target &&
          selected.value?.id === receipt.sessionId
        )
          draft.value = ledger.get(queued.key)
      }
      if (['completed', 'failed', 'waiting_user', 'interrupted'].includes(receipt.state))
        globalThis.BigDogNative?.notifyTask(
          key + ':' + receipt.revision,
          '大狗任务有更新',
          '打开应用查看任务结果或待确认事项',
        )
      await server.api.courier('ack', { id: receipt.id, revision: receipt.revision })
    }
    if (remoteServer === server && chosenRemote.value === target)
      delivered.value = recentReceipts(durable.value.receipts, server.api.baseUrl, target)
    updateOutbox()
  } catch {
    /* A delivery acknowledgement is retried after durable local storage succeeds. */
  } finally {
    syncingReceipts = false
  }
}
async function taskDecision(action, task = activeTask.value) {
  if (!task || !selected.value || decisionBusy.value) return
  const sessionId = selected.value.id,
    epoch = selectionEpoch
  decisionBusy.value = true
  try {
    const confirmed = await new Promise((resolve) =>
      uni.showModal({
        title: action === 'cancel' ? '停止这条请求？' : '确认任务操作',
        content: `“${taskTitle(task)}”\n${action === 'answer' ? '提交补充信息后继续。' : { pause: '暂停此任务。', resume: '继续此任务。', cancel: '只停止这条请求，其他任务不受影响。', retry: '重试此任务。', reconcile: '核对结果后继续此任务。' }[action]}`,
        success: (result) => resolve(result.confirm),
        fail: () => resolve(false),
      }),
    )
    if (!confirmed || !isCurrent(sessionId, epoch)) return
    const params = {
      sessionId,
      taskId: task.id,
      requestId: newRequestId(),
      expectedRevision: task.revision,
    }
    if (action === 'answer') {
      if (!decisionText.value.trim()) return
      await client.rpc('tasks.answer', {
        ...params,
        confirmationId: task.confirmation.id,
        answer: decisionText.value.trim(),
      })
      decisionText.value = ''
    } else
      await client.rpc('tasks.control', {
        ...params,
        action,
        ...(action === 'reconcile' ? { reviewed: true } : {}),
      })
    if (isCurrent(sessionId, epoch)) selectedTaskId.value = ''
    if (isCurrent(sessionId, epoch)) acceptedTaskId.value = task.id
    await refreshChat()
  } catch (reason) {
    setError(reason)
  } finally {
    decisionBusy.value = false
  }
}
async function approveTask(permission, allowed) {
  const task = activeTask.value
  if (!task || !selected.value || decisionBusy.value) return
  const sessionId = selected.value.id,
    epoch = selectionEpoch
  decisionBusy.value = true
  try {
    await client.rpc('tasks.approve', {
      sessionId,
      taskId: task.id,
      confirmationId: task.confirmation.id,
      expectedRevision: task.revision,
      permissionId: permission.id,
      allowed,
    })
    if (isCurrent(sessionId, epoch)) {
      acceptedTaskId.value = task.id
      notice.value = allowed
        ? '已允许这次操作，正在同步执行状态。'
        : '已拒绝这次操作，正在同步任务状态。'
      await refreshChat()
    }
  } catch (reason) {
    setError(reason)
  } finally {
    decisionBusy.value = false
  }
}
async function openArtifact(artifact) {
  if (!selected.value || downloadingId.value) return
  const id = selected.value.id,
    epoch = selectionEpoch
  downloadingId.value = artifact.id
  fileProgress.value = 0
  currentFile.value = artifact
  plainView.value = false
  webDocument.value = null
  error.value = ''
  previewImage.value = ''
  imageArtifactId.value = ''
  imageZoom.value = 1
  imageRotation.value = 0
  previewText.value = ''
  pdfContent.value = ''
  pdfPage.value = 0
  pdfPages.value = 0
  previewHint.value =
    records.value.find((record) => record.files?.some((file) => file.name === artifact.name))
      ?.outcome === 'partial'
      ? '这份成果只完成了部分操作；若页面为空，请返回成果记录核对尚未写入的内容。'
      : ''
  try {
    const capability = artifactCapability(artifact)
    if (capability.preview === 'image') {
      const file = capability.visionDirect
        ? artifact
        : await client.rpc('artifacts.preview', { sessionId: id, artifactId: artifact.id })
      const bytes = await client.readArtifact(id, file, (p) => {
        fileProgress.value = p
      })
      if (!isCurrent(id, epoch)) return
      previewImage.value = 'data:' + file.mime + ';base64,' + toBase64(bytes)
      previewName.value = artifact.name
      imageArtifactId.value = artifact.id
      screen.value = 'preview'
      return
    }
    if (capability.preview === 'metadata' && !documentFileType(artifact)) {
      previewName.value = artifact.name
      previewText.value = `${artifact.name}\n${Math.round((artifact.bytes || 0) / 1024)} KB\n${mobileFileCapability(artifact)}\n当前格式仅提供文件信息，不会执行或尝试解析未知内容。`
      screen.value = 'preview'
      return
    }
    let portableReader = !!globalThis.BigDogNative
    // #ifdef H5
    if (
      !globalThis.BigDogNative &&
      (documentFileType(artifact) || (capability.mobilePdfPreview && capability.parser !== 'plain'))
    ) {
      webDocument.value = { session: id, artifact }
      previewName.value = artifact.name
      screen.value = 'preview'
      return
    }
    portableReader = true
    // #endif
    if (portableReader) {
      let file = artifact
      const type = documentFileType(artifact)
      if (
        (type && type !== 'pdf') ||
        (capability.mobilePdfPreview && capability.parser !== 'plain')
      )
        file = await client.rpc('artifacts.preview', { sessionId: id, artifactId: artifact.id })
      const bytes = await client.readArtifact(id, file, (p) => {
        fileProgress.value = p
      })
      if (!isCurrent(id, epoch)) return
      previewName.value = artifact.name
      previewText.value = ''
      if (file.mime.startsWith('text/') || artifactCapability(file).parser === 'plain')
        previewText.value = textContent(bytes)
      else {
        const encoded = toBase64(bytes)
        if (file.mime === 'application/pdf') {
          pdfContent.value = encoded
          if (!(await turnPdf(0))) throw new Error('PDF_PREVIEW_FAILED')
        } else if (file.mime.startsWith('image/'))
          previewImage.value = `data:${file.mime};base64,${encoded}`
        else throw new Error('PREVIEW_UNSUPPORTED')
      }
      screen.value = 'preview'
      return
    }
    const url = client.artifactUrl(id, artifact.id)
    const textFile = capability.parser === 'plain'
    if (textFile) {
      if (artifact.bytes > 2 * 1024 * 1024) throw new Error('FILE_TOO_LARGE')
      const result = await uniRequest({
        url,
        method: 'GET',
        timeout: 15000,
        header: client.authorization(),
        dataType: 'text',
        responseType: 'text',
      })
      if (result.statusCode !== 200) throw new Error('DOWNLOAD_FAILED')
      if (!isCurrent(id, epoch)) return
      previewText.value = String(result.data)
      previewName.value = artifact.name
      screen.value = 'preview'
      return
    }
    const result = await new Promise((resolve, reject) =>
      uni.downloadFile({
        url,
        header: client.authorization(),
        timeout: 60000,
        success: resolve,
        fail: reject,
      }),
    )
    if (result.statusCode !== 200) throw new Error('DOWNLOAD_FAILED')
    if (!isCurrent(id, epoch)) return
    if (capability.preview === 'image') {
      uni.previewImage({ urls: [result.tempFilePath], current: result.tempFilePath })
    } else {
      const fileType = documentFileType(artifact)
      if (!fileType) throw new Error('UNSUPPORTED_DOCUMENT')
      let filePath = result.tempFilePath
      // #ifdef APP-PLUS
      filePath = await ensureDocumentExtension(filePath, fileType, plus, newRequestId)
      // #endif
      if (!isCurrent(id, epoch)) return
      await new Promise((resolve, reject) =>
        uni.openDocument({
          filePath,
          fileType,
          showMenu: true,
          success: resolve,
          fail: reject,
        }),
      )
    }
  } catch (reason) {
    if (isCurrent(id, epoch)) {
      const fileErrors = {
        FILE_TOO_LARGE: '文件较大，请先在电脑查看。',
        UNSUPPORTED_DOCUMENT: '这种文件暂不支持手机阅读，请在电脑查看。',
        DOCUMENT_PATH_FAILED: '文件已下载，但未能准备阅读副本，请重试或在电脑查看。',
        PDF_PREVIEW_FAILED: 'PDF 预览失败，请在电脑核对文件是否加密或损坏。',
        PREVIEW_FAILED: '电脑未能生成文件预览，请稍后重试或在电脑查看。',
      }
      error.value =
        fileErrors[reason?.message] ||
        (nativeReader
          ? '暂时无法读取文件预览，请确认电脑连接仍有效。'
          : '暂时无法打开该文件。PDF 和 Office 原件需要设备上有相应阅读应用；也请确认电脑连接仍有效。')
    }
  } finally {
    downloadingId.value = ''
  }
}
let nextBot = 0,
  nextCatalog = 0,
  nextReceipt = 0,
  nextPush = 0
function startPolling() {
  clearInterval(timer)
  timer = setInterval(() => {
    if (
      !foreground ||
      !connected.value ||
      transferBusy.value ||
      manualDisconnect ||
      reconnecting ||
      probingLink
    )
      return
    const now = Date.now()
    if (recovery.blocked) return
    if (remoteMode.value && !remoteLink?.stats()?.connected && recovery.due === Infinity)
      recovery.kick(now)
    if (!hostOnline.value && recovery.due === Infinity) recovery.kick(now)
    if (recovery.due <= now) {
      void checkLink()
      return
    }
    if (!hostOnline.value) return
    if (queueItems.value.length) void flushOutbox()
    if (now >= nextReceipt) {
      nextReceipt =
        now + (queueItems.value.some((item) => item.status === 'server-queued') ? 3600 : 45000)
      void syncRemoteReceipts()
    }
    if (now >= nextPush) {
      nextPush = now + 60000
      void syncPush()
    }
    if (now >= nextBot) {
      nextBot = now + (botPanel.value ? 5500 : 30000)
      void syncBot()
    }
    routeLabel.value = remoteLink?.stats()?.mode || ''
    const listVisible = screen.value === 'sessions' || drawerOpen.value
    if (now >= nextCatalog && !settingsOpen.value) {
      nextCatalog = now + (listVisible ? 9000 : 45000)
      void refreshSessions()
    }
    if (
      now >= pollDue &&
      !settingsOpen.value &&
      !botPanel.value &&
      !drawerOpen.value &&
      screen.value === 'conversation' &&
      !busy.value
    )
      void refreshChat(false, true)
  }, 1800)
}
let restoredConnection = false
async function restoreConnection() {
  if (manualDisconnect || restoredConnection || connected.value || !durable.value.connection) return
  restoredConnection = true
  await reconnectSaved()
  if (!connected.value && !error.value)
    error.value = '上次连接的电脑暂时不可达。请重连或扫描新的电脑二维码。'
}
function onNativeForeground() {
  foreground = true
  startPolling()
  if (!connected.value) void restoreConnection()
  else networkChanged()
}
function flushInput() {
  try {
    ledger.flush()
  } catch (reason) {
    setError(reason)
  }
}
function onNativeBackground() {
  foreground = false
  clearInterval(timer)
  clearTimeout(networkTimer)
  flushInput()
}
onShow(onNativeForeground)
onHide(onNativeBackground)
const onNativeBack = () => {
  if (
    botPanel.value ||
    aboutOpen.value ||
    settingsOpen.value ||
    showTaskPanel.value ||
    showOutbox.value ||
    drawerOpen.value ||
    screen.value === 'conversation' ||
    screen.value === 'preview'
  )
    back()
  else globalThis.BigDogNative?.closeApp()
}
const onEscape = (event) => {
  if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229) back()
}
globalThis.addEventListener?.('online', networkChanged)
globalThis.addEventListener?.('bigdog-network-change', networkChanged)
globalThis.navigator?.connection?.addEventListener?.('change', networkChanged)
globalThis.addEventListener?.('keydown', onEscape)
globalThis.addEventListener?.('bigdog-back', onNativeBack)
globalThis.addEventListener?.('bigdog-foreground', onNativeForeground)
globalThis.addEventListener?.('bigdog-background', onNativeBackground)
onUnmounted(() => {
  onNativeBackground()
  globalThis.removeEventListener?.('bigdog-network-change', networkChanged)
  connectionEpoch++
  clearTimeout(networkTimer)
  resetRestore()
  globalThis.removeEventListener?.('online', networkChanged)
  globalThis.navigator?.connection?.removeEventListener?.('change', networkChanged)
  void remoteLink?.close()
  clearInterval(timer)
  systemTheme?.removeEventListener?.('change', updateNativeAppearance)
  globalThis.removeEventListener?.('keydown', onEscape)
  client.disconnect()
  globalThis.removeEventListener?.('bigdog-back', onNativeBack)
  globalThis.removeEventListener?.('bigdog-foreground', onNativeForeground)
  globalThis.removeEventListener?.('bigdog-background', onNativeBackground)
})
</script>

<template>
  <view
    class="app-shell"
    :data-screen="screen"
    :data-theme="theme"
    :class="{ 'large-text': largeText }"
  >
    <view
      v-if="connected"
      class="drawer-backdrop"
      :class="{ open: drawerOpen }"
      @click="drawerOpen = false"
    />
    <view
      v-if="connected"
      class="sessions-sidebar"
      :class="{ open: drawerOpen }"
      aria-label="对话列表"
    >
      <SessionDrawer
        :sessions="sessions"
        :more="sessions.length < sessionTotal"
        :loading-more="loadingSessions"
        @more="refreshSessions(true)"
        :selected-id="selected?.id"
        :host-name="hostName"
        :online="hostOnline"
        :busy="busy"
        @open="openSession"
        @new="createSession"
        @refresh="refreshSessions"
        @settings="openSettings"
        @close="drawerOpen = false"
      />
    </view>
    <view class="main-pane">
      <view class="mobile-transfer-status" v-if="uploading || saveInProgress" role="status">
        <text
          >{{ uploading ? '上传附件 ' + uploadProgress : '下载原件 ' + downloadProgress }}%</text
        >
        <view class="mobile-track"
          ><view :style="{ width: (uploading ? uploadProgress : downloadProgress) + '%' }"
        /></view>
        <button class="quiet-button" @click="cancelFileTransfer">取消</button>
      </view>
      <view class="topbar" :class="{ 'preferences-topbar': settingsOpen }">
        <button
          v-if="settingsOpen || screen === 'preview'"
          class="icon-button glass"
          aria-label="返回"
          @click="back"
        >
          <AppIcon name="back" />
        </button>
        <button
          v-else-if="connected"
          class="icon-button glass menu-button"
          aria-label="打开对话列表"
          @click="openDrawer"
        >
          <AppIcon name="menu" />
        </button>
        <view class="title-pill">
          <text class="brand-title">{{
            settingsOpen
              ? '设置'
              : screen === 'preview'
                ? previewName
                : screen === 'conversation'
                  ? selectedTitle
                  : 'AI 大狗'
          }}</text>
          <text v-if="!settingsOpen" class="brand-subtitle"
            ><text class="status-dot" :class="{ online: hostOnline }" />{{
              connected
                ? hostOnline
                  ? hostName + ' · ' + routeText
                  : routeText
                : '手机与电脑，同一份对话'
            }}</text
          >
        </view>
        <view class="topbar-spacer" />
        <button
          v-if="botAvailable && connected && !settingsOpen && screen === 'conversation'"
          class="icon-button glass"
          aria-label="Bot 待办与通知"
          @click="openBot(botUnread ? 'notices' : 'board')"
        >
          <AppIcon :name="botUnread ? 'bell' : 'tasks'" />
        </button>
        <button
          v-if="
            connected &&
            !settingsOpen &&
            (screen === 'preview' || (screen === 'conversation' && tab === 'files')) &&
            (hasNewMessages || activeTask?.state === 'waiting_user')
          "
          class="update-button"
          @click="showConversationUpdates"
        >
          {{ activeTask?.state === 'waiting_user' ? '待确认' : '新消息' }}
        </button>
        <button
          v-if="connected && !settingsOpen && screen !== 'preview'"
          class="icon-button glass"
          aria-label="新对话"
          :disabled="busy"
          @click="createSession"
        >
          <AppIcon name="new" />
        </button>
      </view>
      <text
        v-if="connected && (error || syncError) && !showTaskPanel && !showOutbox"
        class="error banner"
        role="alert"
        >{{ error || syncError }}</text
      >
      <view v-if="connected && queueItems.length && !settingsOpen" class="outbox-banner"
        ><button @click="showOutbox = true">
          {{ queuedCount ? `${queuedCount} 条等待接收` : ''
          }}{{ queuedCount && blockedCount ? ' · ' : ''
          }}{{ blockedCount ? `${blockedCount} 条需处理` : '' }} · 查看
        </button></view
      >

      <scroll-view v-if="settingsOpen" scroll-y class="main-scroll">
        <SettingsView
          :host-name="hostName"
          :online="hostOnline"
          :route="routeText"
          :remote="remoteMode"
          :loopback="isLoopback(serverAddress)"
          :relay-only="relayOnly"
          :reconnecting="connectingAgain"
          :locked="sending || connectingAgain || transferBusy || !!savingId || !!downloadingId"
          :pending-count="queueItems.length"
          :diagnostics="networkStatus"
          :light-mode="lightMode"
          @light="setLightMode"
          @probe="checkLink(true)"
          :push-status="pushStatus"
          :theme="theme"
          :large-text="largeText"
          :version="mobileVersion"
          @route="selectRoute"
          @disconnect="disconnect"
          @outbox="showOutbox = true"
          @push="enablePush"
          @appearance="theme = $event"
          @font="largeText = $event"
          @about="aboutOpen = true"
          @licenses="openLicenses"
        />
      </scroll-view>
      <scroll-view v-else-if="!connected" scroll-y class="main-scroll">
        <view class="connect-card">
          <view class="link-intro">
            <view class="link-logo"
              ><image src="/static/dog-welcome.png" class="welcome-dog" mode="aspectFit"
            /></view>
            <text class="headline">{{ scannedInvitation ? '确认配对电脑' : '连接你的电脑' }}</text>
            <text v-if="!scannedInvitation" class="description"
              >在电脑打开「设置 → 手机协作」生成二维码。同一 Wi-Fi
              无需登录，跨网时在电脑登录大狗云即可。</text
            >
          </view>
          <view v-if="!scannedInvitation" class="pairing-actions">
            <button class="primary" :disabled="busy" @click="scanInvitation('camera')">
              <AppIcon name="scan" />扫描电脑二维码
            </button>
            <button :disabled="busy" @click="scanInvitation('image')">
              <AppIcon name="image" />从图片识别
            </button>
          </view>
          <view v-if="!scannedInvitation" class="field pair-paste">
            <text>或粘贴配对码</text>
            <textarea
              :value="invitationText"
              :disabled="busy"
              :maxlength="2048"
              :auto-height="true"
              placeholder="粘贴电脑复制的完整配对码"
              @input="pastedCode"
            />
          </view>
          <view v-if="scannedInvitation" class="pairing-target">
            <AppIcon name="computer" />
            <text class="session-title">{{ scannedInvitation.name }}</text>
            <text
              v-if="
                scannedInvitation.certificate &&
                durable.host(scannedInvitation.server)?.hostId &&
                durable.host(scannedInvitation.server)?.hostId !== scannedInvitation.host
              "
              class="error"
              >此地址对应的电脑已更换。请核对新电脑的二维码，确认后会更新配对记录。</text
            >
            <text class="muted">{{
              scannedInvitation.certificate
                ? '同一 Wi-Fi · 加密直连'
                : isManagedServer(scannedInvitation.server)
                  ? '大狗云 · 加密中转'
                  : scannedInvitation.server
            }}</text>
            <text class="muted">{{
              scannedInvitation.certificate
                ? '请连接电脑所在的局域网，核对电脑名称后确认。'
                : isLoopback(scannedInvitation.server)
                  ? '本机调试邀请。普通手机请改用可访问的 HTTPS 服务。'
                  : '可跨 Wi-Fi 和移动网络连接。'
            }}</text>
            <text class="muted">连接后，本机可以查看对话、读取成果并向这台电脑提交任务。</text>
          </view>
          <text v-if="error" class="error" role="alert">{{ error }}</text>
          <text v-if="busy && pairingProgress" class="muted" role="status">{{
            pairingProgress
          }}</text>
          <button
            v-if="invitationText.trim()"
            class="primary"
            :disabled="busy"
            @click="acceptInvitation"
          >
            {{ busy ? '正在连接…' : scannedInvitation ? '确认连接这台电脑' : '识别配对码' }}
          </button>
          <button
            v-if="scannedInvitation"
            class="quiet-button"
            :disabled="busy"
            @click="replaceInvitation"
          >
            更换二维码或配对码
          </button>
          <button
            v-if="durable.value.connection && !invitationText"
            :disabled="busy"
            @click="reconnectSaved()"
          >
            {{
              busy ? '正在连接…' : '重连 · ' + (durable.value.connection?.hostName || '上次的电脑')
            }}
          </button>
          <text v-if="!scannedInvitation && !advancedConnection" class="pair-tips"
            >同一 Wi-Fi 可直连。使用大狗云时支持移动网络，配对后自动重连。</text
          >
          <button
            v-if="!scannedInvitation"
            class="quiet-button"
            @click="advancedConnection = !advancedConnection"
          >
            {{ advancedConnection ? '收起高级连接' : '高级连接' }}
          </button>
          <view v-if="advancedConnection && !scannedInvitation" class="remote-fields">
            <button class="quiet-button" @click="remoteMode = !remoteMode">
              {{ remoteMode ? '切换本地直连' : '使用远程服务器' }}
            </button>
            <view v-if="remoteMode" class="remote-fields">
              <view class="field"
                ><text>服务器</text
                ><input
                  v-model="serverAddress"
                  placeholder="https://remote.example.com"
                  :disabled="busy"
              /></view>
              <view class="field"
                ><text>连接账号</text
                ><input v-model="remoteAccount" placeholder="自部署服务账号" :disabled="busy"
              /></view>
              <view class="field"
                ><text>连接密码</text
                ><input
                  v-model="remotePassword"
                  password
                  placeholder="已授权设备可留空"
                  :disabled="busy"
              /></view>
              <view class="segmented" aria-label="连接方式">
                <button :class="{ selected: !relayOnly }" @click="relayOnly = false">
                  自动选择
                </button>
                <button :class="{ selected: relayOnly }" @click="relayOnly = true">
                  仅加密中继
                </button>
              </view>
              <button :disabled="busy" @click="discoverRemote">查看我的电脑</button>
              <button
                v-for="device in remoteDevices"
                :key="device.deviceId"
                @click="chosenRemote = device.deviceId"
              >
                {{ chosenRemote === device.deviceId ? '✓ ' : '' }}{{ device.name }} ·
                {{ device.online ? '在线' : '离线' }}
              </button>
            </view>
            <view v-else class="field"
              ><text>电脑地址</text
              ><input
                v-model="address"
                :disabled="busy"
                placeholder="http://127.0.0.1:48219"
                :maxlength="200"
            /></view>
            <view class="field"
              ><text>配对码</text
              ><input
                v-model="pairingCode"
                :disabled="busy"
                placeholder="首次连接输入配对码，已配对可留空"
                :maxlength="128"
            /></view>
            <view class="field"
              ><text>设备名称</text
              ><input v-model="deviceName" :disabled="busy" placeholder="我的手机" :maxlength="80"
            /></view>
            <button class="primary" :disabled="busy" @click="connect">
              {{ busy ? '正在连接…' : '连接电脑' }}
            </button>
            <text class="footnote"
              >首次连接需要电脑提供的配对码；之后使用本机设备密钥恢复连接。</text
            >
          </view>
        </view>
      </scroll-view>

      <scroll-view v-else-if="screen === 'sessions'" scroll-y class="main-scroll"
        ><view class="reading-column">
          <view v-if="botAvailable" class="phone-bot-entry">
            <button @click="openBot('board')"><AppIcon name="tasks" />Bot 待办看板</button>
            <button @click="openBot('notices')">
              <AppIcon name="bell" />通知{{ botUnread ? ' · ' + botUnread : '' }}
            </button>
          </view>
          <text v-if="notice" class="notice">{{ notice }}</text>
          <view v-if="!attentionSessions.length" class="empty welcome"
            ><image src="/static/dog-welcome.png" mode="aspectFit" /><text class="empty-title"
              >今天想做些什么？</text
            ><text>让电脑处理任务，随时在这里查看进展。</text
            ><button class="primary" :disabled="busy" @click="createSession">
              开始新对话
            </button></view
          >
          <view v-if="attentionSessions.length" class="settings-group"
            ><text class="settings-label">需要你确认 · {{ attentionSessions.length }}</text
            ><button
              v-for="session in attentionSessions"
              :key="session.id"
              class="settings-row"
              @click="openAttentionSession(session)"
            >
              <AppIcon name="tasks" /><view class="session-copy"
                ><text class="session-title">{{ session.title }}</text
                ><text class="muted">{{ session.attention.title }}</text></view
              ><AppIcon name="chevron" /></button
          ></view>
          <view v-if="sessions.length"
            ><text class="recent-heading">最近对话</text
            ><button
              v-for="session in sessions.slice(0, 5)"
              :key="session.id"
              class="recent-session"
              @click="openSession(session)"
            >
              <AppIcon :name="session.kind === 'file' ? 'file' : 'chat'" /><view
                class="session-copy"
                ><text class="session-title">{{ session.title || '新对话' }}</text
                ><text v-if="session.kind === 'file'" class="muted">文件对话 · 只读</text></view
              ><text v-if="session.unread" class="activity-unread">未读</text>
              <text v-else-if="session.running" class="activity-running">进行中</text>
              <AppIcon name="chevron" /></button
          ></view> </view
      ></scroll-view>

      <template v-else-if="screen === 'preview'">
        <view class="preview-toolbar">
          <text class="preview-label">{{
            pdfPages || webDocument
              ? 'PDF / Office 只读预览'
              : previewImage
                ? '图片预览'
                : tabular
                  ? '表格预览'
                  : '文本预览'
          }}</text>
          <button v-if="formattedText" class="preview-toggle" @click="plainView = !plainView">
            {{ plainView ? '格式视图' : '查看原文' }}
          </button>
          <button
            class="primary original-action"
            v-if="currentFile && !webDocument"
            :disabled="!!savingId"
            @click="saveOriginal(currentFile)"
          >
            <AppIcon name="download" />{{
              savingId
                ? '保存中 ' + downloadProgress + '%'
                : nativeReader
                  ? '保存原件'
                  : '下载原文件'
            }}
          </button>
        </view>
        <view v-if="pdfPages || imageArtifactId" class="page-tools">
          <template v-if="pdfPages">
            <button :disabled="pdfPage === 0" aria-label="上一页" @click="turnPdf(-1)">
              上一页
            </button>
            <text>{{ pdfPage + 1 }} / {{ pdfPages }}</text>
            <button :disabled="pdfPage + 1 >= pdfPages" aria-label="下一页" @click="turnPdf(1)">
              下一页
            </button>
          </template>
          <template v-else-if="imageArtifacts.length > 1">
            <button :disabled="imagePosition <= 0 || !!downloadingId" @click="moveImage(-1)">
              上一张
            </button>
            <text>{{ imagePosition + 1 }} / {{ imageArtifacts.length }}</text>
            <button
              :disabled="imagePosition + 1 >= imageArtifacts.length || !!downloadingId"
              @click="moveImage(1)"
            >
              下一张
            </button>
          </template>
          <view class="zoom-strip">
            <button aria-label="缩小" :disabled="imageZoom <= 0.5" @click="imageScale(-0.25)">
              −
            </button>
            <button aria-label="恢复原始尺寸" @click="imageZoom = 1">
              {{ Math.round(imageZoom * 100) }}%
            </button>
            <button aria-label="放大" :disabled="imageZoom >= 4" @click="imageScale(0.25)">
              ＋
            </button>
            <button v-if="imageArtifactId" @click="imageRotate">旋转</button>
          </view>
        </view>
        <scroll-view
          scroll-y
          :scroll-x="!!(previewImage || tabular)"
          class="main-scroll file-reader"
          :key="currentFile?.id + '-' + pdfPage + '-' + plainView"
        >
          <view class="reading-column" :class="{ 'visual-content': !!previewImage }">
            <text v-if="previewHint" class="preview-note">{{ previewHint }}</text>
            <image
              v-if="previewImage"
              :src="previewImage"
              mode="widthFix"
              class="preview-image"
              :style="{
                width: Math.round(imageZoom * 100) + '%',
                transform: 'rotate(' + imageRotation + 'deg)',
              }"
            />
            <OfficeWebPreview
              v-else-if="webDocument && selected?.id === webDocument.session"
              :key="webDocument.artifact.id"
              :client="client"
              :artifact="webDocument.artifact"
              :session="webDocument.session"
            />
            <view v-else-if="tabular" class="csv-wrap">
              <text class="reader-help"
                >{{ tabular.rows.length }} 行 · {{ tabular.width }} 列{{
                  tabular.clipped ? ' · 内容已截取，请保存原件查看全部' : ''
                }}</text
              >
              <view class="csv-grid" role="table">
                <view v-for="(row, r) in tabular.rows" :key="r" class="csv-row" role="row">
                  <text class="csv-number">{{ r + 1 }}</text
                  ><text v-for="col in tabular.width" :key="col" role="cell" selectable>{{
                    row[col - 1] || ''
                  }}</text>
                </view>
              </view>
            </view>
            <view
              v-else-if="['md', 'markdown'].includes(extension) && !plainView"
              class="md-document"
              ><MessageContent :text="previewText"
            /></view>
            <text
              v-else
              class="file-text"
              :class="{ source: ['html', 'htm', 'json'].includes(extension) }"
              selectable
              >{{ plainView ? previewText : jsonText }}</text
            >
          </view>
        </scroll-view>
      </template>

      <template v-else>
        <view class="tabs"
          ><button :class="{ selected: tab === 'chat' }" @click="tab = 'chat'">对话</button
          ><button :class="{ selected: tab === 'files' }" @click="showFiles">
            成果与文件 <text v-if="artifacts.length">{{ artifacts.length }}</text>
          </button></view
        >
        <scroll-view
          v-show="tab === 'chat'"
          scroll-y
          class="chat-scroll message-scroller"
          :scroll-top="chatScrollTop"
          @scroll="onChatScroll"
          @scrolltoupper="loadOlder"
          :scroll-into-view="scrollAnchor"
          :scroll-with-animation="false"
          ><view class="reading-column">
            <view v-if="loadingChat" class="empty"><text>正在同步对话…</text></view>
            <button
              v-if="historyMore"
              class="history-note"
              :disabled="loadingOlder || !hostOnline"
              @click="loadOlder"
            >
              {{
                loadingOlder
                  ? '正在加载…'
                  : hostOnline
                    ? '加载更早的消息'
                    : '联网后可加载更早的消息'
              }}
            </button>
            <view v-if="!loadingChat && !messages.length" class="empty"
              ><image src="/static/dog-welcome.png" mode="aspectFit" /><text class="empty-title"
                >想让大狗帮你做什么？</text
              ><text>对话、记忆和文件与电脑保持一致。</text></view
            >
            <view
              v-for="message in messages"
              :key="message.id"
              :id="'message-' + message.id"
              class="message"
              :class="message.role"
              ><view v-if="message.role !== 'user'" class="message-role"
                ><image src="/static/dog-welcome.png" mode="aspectFit" /><text>AI 大狗</text></view
              ><view class="bubble"
                ><MessageContent v-if="message.role === 'assistant'" :text="message.text" /><text
                  v-else
                  selectable
                  >{{ message.text }}</text
                ></view
              ></view
            >
            <view id="message-bottom" class="message-bottom" /> </view
        ></scroll-view>
        <scroll-view v-show="tab === 'files'" scroll-y class="chat-scroll"
          ><view class="reading-column">
            <view class="files-title"
              ><text>成果与文件</text><text class="muted">{{ artifacts.length }} 份</text></view
            >
            <text v-if="resultsError" class="error banner" role="alert">{{ resultsError }}</text>
            <view v-if="!resultsError && !artifacts.length && !records.length" class="empty"
              ><AppIcon name="file" /><text class="empty-title">还没有成果文件</text
              ><text>电脑完成任务后，文件会显示在这里。</text></view
            >
            <view v-if="artifacts.length > 1" class="file-search">
              <AppIcon name="search" /><input
                v-model="fileSearch"
                placeholder="搜索文件名或扩展名"
                aria-label="搜索文件"
              />
              <button v-if="fileSearch" aria-label="清除搜索" @click="fileSearch = ''">
                <AppIcon name="close" />
              </button>
            </view>
            <scroll-view scroll-x class="category-scroll" v-if="fileChoices.length > 2">
              <view class="file-filters"
                ><button
                  v-for="choice in fileChoices"
                  :key="choice[0]"
                  :class="{ selected: fileType === choice[0] }"
                  @click="fileType = choice[0]"
                >
                  {{ choice[1] }}
                </button></view
              >
            </scroll-view>
            <text class="reader-help" v-if="artifacts.length && !displayedFiles.length"
              >没有匹配的文件</text
            >
            <view class="files-grid">
              <view
                v-for="artifact in displayedFiles"
                :key="artifact.id"
                class="file-card"
                :data-kind="fileGroup(artifact.name)"
                role="button"
                tabindex="0"
                @keydown.enter.self="openArtifact(artifact)"
                @click="openArtifact(artifact)"
              >
                <text
                  class="file-badge"
                  :class="{ 'is-pdf': artifact.name.toLowerCase().endsWith('.pdf') }"
                  >{{ artifact.name?.split('.').pop()?.slice(0, 5).toUpperCase() || 'FILE' }}</text
                >
                <view class="session-copy">
                  <text class="session-title">{{ artifact.name }}</text>
                  <text class="muted"
                    >{{ fileSize(artifact.bytes) }} ·
                    {{
                      downloadingId === artifact.id
                        ? '正在打开 ' + fileProgress + '%'
                        : savingId === artifact.id
                          ? '正在保存 ' + downloadProgress + '%'
                          : mobileFileCapability(artifact)
                    }}</text
                  >
                </view>
                <button
                  class="file-download"
                  :disabled="!!savingId"
                  :aria-label="'保存原件 ' + artifact.name"
                  @click.stop="saveOriginal(artifact)"
                >
                  <AppIcon name="download" />
                </button>
              </view>
            </view>
            <text v-if="records.length" class="settings-label">任务记录</text>
            <view v-for="(record, index) in records" :key="record.id || index" class="result-card"
              ><text class="session-title">{{
                resultLabels[record.outcome] || '任务成果记录'
              }}</text
              ><text class="muted">{{
                record.files?.map((file) => file.name).join('、') || '无文件变更'
              }}</text
              ><text class="muted">{{ new Date(record.occurredAt).toLocaleString() }}</text></view
            >
            <text class="reader-help">{{
              nativeReader
                ? '文本、图片与 PDF 可直接查看；Office 文件由电脑生成只读预览。'
                : '点开文件可查看内容。浏览器还可以下载 Office 原件。'
            }}</text>
            <view v-if="remoteMode && !readOnly" class="task-actions">
              <button @click="showTransfer = !showTransfer">
                {{ showTransfer ? '收起迁移设置' : '迁移到另一台电脑…' }}
              </button>
              <view v-if="showTransfer">
                <text>当前执行电脑：{{ hostName }}</text>
                <button
                  v-for="device in remoteDevices.filter((d) => d.deviceId !== chosenRemote)"
                  :key="device.deviceId"
                  @click="transferTarget = device.deviceId"
                >
                  {{ transferTarget === device.deviceId ? '✓ ' : '' }}{{ device.name }}
                </button>
                <input v-model="transferCode" placeholder="目标电脑首次配对码，已配对可留空" />
                <button :disabled="transferBusy || !transferTarget" @click="transferSession">
                  迁移会话、记忆与成果
                </button>
              </view>
              <text v-if="transferProgress">{{ transferProgress }}</text>
            </view>
          </view></scroll-view
        >

        <button v-if="tab === 'chat' && hasNewMessages" class="latest-button" @click="bottom">
          新消息 · 查看最新 ↓
        </button>
        <view class="composer-deck">
          <button
            v-if="
              (tasks.length || !tasksAvailable) &&
              (tab === 'chat' || activeTask?.state === 'waiting_user')
            "
            class="task-dock"
            :class="{ 'needs-action': activeTask?.state === 'waiting_user' }"
            @click="openTasks"
          >
            <text
              class="status-dot"
              :class="
                tasksAvailable
                  ? taskOutcome(activeTask, records) || activeTask?.state
                  : 'unavailable'
              "
            /><text>{{ taskLabel }}</text
            ><text class="dock-title muted">{{
              taskStep || (activeTask ? taskTitle(activeTask) : '')
            }}</text
            ><text class="dock-action">{{
              activeTask?.state === 'waiting_user' ? '核对并继续' : '任务详情'
            }}</text
            ><AppIcon name="chevron" />
          </button>
          <view v-if="tab === 'chat' && readOnly" class="composer readonly-note"
            ><text>文件对话在手机只读。可新建 AI 大狗对话，告诉它需要处理的文件。</text
            ><text v-if="draft" selectable>已保留草稿：{{ draft }}</text
            ><button class="quiet-button" :disabled="busy" @click="createSession">
              新建 AI 大狗对话
            </button></view
          >
          <template v-else-if="tab === 'chat'">
            <text
              v-if="
                composerNotice &&
                (pendingDraft || !hostOnline || activeTask?.state === 'queued' || sending)
              "
              class="composer-note"
              role="status"
              >{{ composerNotice }}</text
            >
            <view class="composer">
              <text v-if="pendingFiles.length" class="attachment-note"
                >共 {{ pendingFiles.length }} 个附件 · 发送时传至电脑，旧格式将生成工作副本</text
              >
              <view class="picked-files" v-if="pendingFiles.length">
                <view v-for="(item, index) in pendingFiles" :key="index" class="picked-file">
                  <AppIcon name="file" /><text>{{ item.name }}</text
                  ><text class="muted">{{ fileSize(item.size) }}</text>
                  <button
                    :aria-label="'移除 ' + item.name"
                    :disabled="sending"
                    @click="pendingFiles.splice(index, 1)"
                  >
                    <AppIcon name="close" />
                  </button>
                </view>
              </view>
              <textarea
                :value="draft"
                :disabled="sending && pendingFiles.length > 0"
                @input="saveDraft"
                :maxlength="8000"
                :auto-height="true"
                :cursor-spacing="16"
                :adjust-position="true"
                placeholder="告诉大狗你想做什么…"
                aria-label="消息" /><view class="composer-footer"
                ><button
                  v-if="uploadSupported"
                  class="composer-context"
                  @click="chooseFiles"
                  :disabled="sending || pendingFiles.length >= 4"
                >
                  <AppIcon name="attach" /><text>加附件</text></button
                ><button v-else class="composer-context" @click="showFiles">
                  <AppIcon name="file" /><text>文件</text>
                </button>
                <text class="muted">{{
                  sending
                    ? pendingFiles.length
                      ? '传输中 ' + uploadProgress + '%'
                      : '等待接收…'
                    : pendingDraft
                      ? '已保存待收'
                      : pendingFiles.length
                        ? '原件发送至电脑'
                        : '由电脑执行'
                }}</text
                ><button
                  class="primary send-button"
                  aria-label="发送消息"
                  :disabled="sending || pendingDraft || !draft.trim()"
                  @click="send"
                >
                  <AppIcon name="send" /></button></view
            ></view>
          </template>
        </view>
      </template>
    </view>
    <AppSheet v-if="botPanel && botHome" title="大狗 Bot" @close="botPanel = false">
      <BotBoard
        :key="botHome.sessionId"
        ref="botView"
        :connection="botClient"
        :home="botHome"
        :homes="botHomes"
        :online="hostOnline"
        :initial-tab="botInitial"
        @session="openBotSession"
        @home="(h) => openBot('board', h)"
        @changed="syncBot()"
      />
    </AppSheet>
    <AppSheet v-if="showTaskPanel && selected" title="任务" @close="showTaskPanel = false">
      <text v-if="error || syncError" class="error banner" role="alert">{{
        error || syncError
      }}</text>
      <view class="task-actions"
        ><text class="session-title">{{ loadingChat ? '正在同步任务…' : taskLabel }}</text
        ><view class="task-buttons"
          ><button @click="showTaskList = !showTaskList">
            {{ showTaskList ? '收起列表' : `全部任务 ${tasks.length}` }}</button
          ><button
            v-if="activeTask && isUnread(activeTask)"
            :disabled="!!noticeBusy"
            @click="markTaskRead(activeTask)"
          >
            标为已读
          </button>
          <button @click="refreshChat">刷新状态</button
          ><button v-if="artifacts.length" @click="showTaskResults">
            查看成果 {{ artifacts.length }}
          </button></view
        ></view
      >
      <view class="task-panel">
        <view v-if="showTaskList" class="task-actions">
          <button class="quiet-button" @click="chooseTask('')">自动定位需要处理的任务</button>
          <view v-for="task in taskChoices" :key="task.id" class="task-choice">
            <button @click="chooseTask(task.id)">
              {{ task.id === activeTask?.id ? '当前 · ' : '' }}{{ taskStateLabel(task, records) }} ·
              {{ taskTitle(task) }}
            </button>
            <button v-if="isUnread(task)" :disabled="!!noticeBusy" @click="markTaskRead(task)">
              标为已读
            </button>
            <button
              v-if="task.state === 'queued'"
              :disabled="decisionBusy"
              @click="taskDecision('cancel', task)"
            >
              停止这条排队请求
            </button>
          </view>
        </view>
        <view v-if="activeTask" class="task-caption">
          <text>当前任务：{{ taskTitle(activeTask) }}</text>
          <text v-if="predecessor"
            >正在等待前一任务“{{ taskTitle(predecessor) }}”，请先处理该任务。</text
          >
          <button v-if="predecessor" @click="chooseTask(predecessor.id)">查看前一任务</button>
          <text
            v-else-if="
              activeTask.state === 'waiting_user' && tasks.some((task) => task.state === 'queued')
            "
            >后续请求已排队，先完成下方确认即可继续。</text
          >
        </view>
        <view v-if="taskOutcome(activeTask, records) === 'partial'" class="task-actions">
          <text>这项任务只完成了部分操作，请查看答复和成果记录中的剩余事项。</text>
          <button @click="continueTask">继续未完成事项</button>
        </view>
        <view
          v-if="activeTask && !['completed', 'cancelled'].includes(activeTask.state)"
          class="task-actions"
        >
          <template v-if="activeTask.state === 'failed' && retryBudgetExhausted(activeTask)">
            <text>{{ taskReason(retryBudgetReason(activeTask)) }}</text>
            <button @click="continueTask">准备新的请求</button>
          </template>
          <text v-else-if="activeTask.reason">{{ taskReason(activeTask.reason) }}</text>
          <view
            v-for="permission in activeTask.permissions || []"
            :key="permission.id"
            class="permission-block"
            ><text class="session-title">{{ permissionCopy(permission).title }}</text
            ><text selectable class="permission-preview">{{
              permissionCopy(permission).description
            }}</text
            ><text v-if="permission.expiresAt" class="muted">{{
              permission.expiresAt <= Date.now()
                ? '确认已过期，正在同步任务状态…'
                : `请在 ${new Date(permission.expiresAt).toLocaleTimeString()} 前确认；过期后可重试任务。`
            }}</text
            ><text v-else-if="permission.persistent" class="muted"
              >可稍后确认，执行前会重新核对目标状态。</text
            ><view class="task-buttons"
              ><button :disabled="decisionBusy" @click="approveTask(permission, false)">拒绝</button
              ><button
                :disabled="
                  decisionBusy || (permission.expiresAt && permission.expiresAt <= Date.now())
                "
                class="primary"
                @click="approveTask(permission, true)"
              >
                允许这一次
              </button></view
            ></view
          >
          <view v-if="activeTask.confirmation?.kind === 'clarification'">
            <text>{{ activeTask.confirmation.text }}</text>
            <textarea
              v-model="decisionText"
              placeholder="补充这项任务需要的信息"
              :maxlength="8000"
            />
            <button
              :disabled="decisionBusy || !decisionText.trim()"
              @click="taskDecision('answer')"
            >
              答复并继续
            </button>
          </view>
          <view class="task-buttons">
            <button
              v-if="['queued', 'preparing', 'running', 'verifying'].includes(activeTask.state)"
              :disabled="decisionBusy"
              @click="taskDecision('pause')"
            >
              暂停
            </button>
            <button
              v-if="activeTask.state === 'paused'"
              :disabled="decisionBusy"
              @click="taskDecision('resume')"
            >
              继续
            </button>
            <button
              v-if="activeTask.state === 'failed'"
              :disabled="decisionBusy || retryBudgetExhausted(activeTask)"
              @click="taskDecision('retry')"
            >
              重试
            </button>
            <button
              v-if="!['completed', 'failed', 'cancelled'].includes(activeTask.state)"
              :disabled="decisionBusy"
              @click="taskDecision('cancel')"
            >
              停止任务
            </button>
          </view>
        </view>
      </view>

      <view v-if="!loadingChat && !activeTask" class="empty"><text>当前没有任务</text></view>
    </AppSheet>
    <AppSheet v-if="showOutbox" title="待发与回执" @close="showOutbox = false">
      <text v-if="error" class="error banner" role="alert">{{ error }}</text>
      <view v-if="!queueItems.length" class="empty"><text>没有待发请求</text></view>
      <view v-for="item in queueItems" :key="item.requestId" class="outbox-item"
        ><text class="session-title">{{ outboxSession(item) }}</text
        ><text selectable>{{ item.text }}</text
        ><text class="muted">{{
          item.status === 'blocked'
            ? userError({ code: item.errorCode })
            : item.status === 'server-queued'
              ? '已保存到服务器，等待电脑接收，无需重发。'
              : '已保存在手机，等待恢复连接并核对接收状态。'
        }}</text
        ><button v-if="item.status === 'blocked' && !item.envelope" @click="returnDraft(item)">
          停止重试，保留为草稿</button
        ><text v-else-if="item.status === 'blocked'" class="muted"
          >此请求已交给服务器，请先核对接收状态，避免重复执行。</text
        ></view
      >
      <view v-if="delivered.length" class="task-actions"
        ><text class="session-title">最近的离线请求回执</text
        ><view v-for="item in delivered.slice(0, 10)" :key="item.id" class="receipt-row"
          ><text>{{ item.title }}</text
          ><text class="muted">{{ taskLabels[item.state] || '等待接收' }}</text></view
        ></view
      >
    </AppSheet>
    <AppSheet v-if="aboutOpen" title="关于 AI 大狗" @close="aboutOpen = false"
      ><view class="task-actions"
        ><text class="session-title">AI 大狗 · 手机端 {{ mobileVersion }}</text
        ><text>连接电脑，继续对话、处理任务确认、查看 Office 和 PDF 成果。</text
        ><view v-if="mobileVersion === '1.3.6'" class="group-announcement">
          <text class="session-title">1.3.6 更新 · 加入微信交流群</text>
          <text>新增连接检测、省电同步和文件续传。会话可以按未读、进行中和待确认筛选。</text>
          <image src="/static/wechat-1.3.6.png" mode="aspectFit" style="display:block;width:188px;height:188px;margin:12px auto;background:#fff;border-radius:12px" />
          <text class="muted">截图后在微信「扫一扫」中选择相册，即可识别群二维码。仅在 1.3.6 版展示。</text>
        </view
        ><text class="muted"
          >界面结构与视觉参照 dsh-Go；使用 uni-app 实现并接入大狗 Session 与任务协议。dsh-Go 的
          Flutter 源码、手机自动化和本机引擎未包含在本客户端。</text
        ><text selectable class="muted">https://github.com/ccch1mneyyy/dsh-Go</text
        ><text class="muted"
          >第三方依赖的完整许可随 Android 安装包提供，可在「开源致谢」中阅读。</text
        ></view
      ></AppSheet
    >
  </view>
</template>
