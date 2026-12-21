<script setup>
import { computed, onUnmounted, ref, watch } from 'vue'
import { BOT_LANES, botChoices, botItemStatus } from '@genoffice/project-store/bot-board'
import { botError } from '../lib/bot-board.mjs'
import AppIcon from './AppIcon.vue'
const props = defineProps({
  connection: { type: Object, required: true },
  home: { type: Object, required: true },
  homes: Array,
  online: Boolean,
  initialTab: String,
})
const emit = defineEmits(['session', 'home', 'changed'])
const names = { attention: '待处理', active: '办理中', scheduled: '已安排', closed: '已结束' }
const labels = {
  self: '我来做',
  collaborate: '一起做',
  delegate: '交给 Bot',
  snooze: '稍后提醒',
  dismiss: '忽略',
  complete: '标为完成',
}
const tab = ref(props.initialTab === 'notices' ? 'notices' : 'board'),
  lane = ref('attention'),
  search = ref(''),
  source = ref('')
const result = ref(null),
  feed = ref(null),
  detail = ref(null),
  error = ref(''),
  loading = ref(false),
  busy = ref(false),
  asOf = ref(0)
const form = ref(''),
  text = ref(''),
  date = ref(''),
  time = ref('09:00'),
  dateEnabled = ref(false)
let version = 0,
  selection = 0,
  disposed = false
const filters = computed(() => ({
  lane: lane.value,
  ...(source.value ? { source: source.value } : {}),
  ...(search.value.trim() ? { search: search.value.trim() } : {}),
}))
const session = computed(() => props.home.sessionId)
const percent = computed(() => {
  const p = result.value
  return p && p.total > p.dismissed ? Math.round((100 * p.completed) / (p.total - p.dismissed)) : 0
})
const rpc = (m, p = {}) => props.connection.client.rpc(m, { sessionId: session.value, ...p })
const current = (id, n) => !disposed && session.value === id && n === version
async function refresh(silent = false, more = false) {
  if (
    silent &&
    (busy.value ||
      loading.value ||
      form.value ||
      (!detail.value && result.value?.items.length > 24))
  )
    return
  const id = session.value,
    n = ++version
  if (!props.online) {
    const cached = props.connection.cached(id, filters.value)
    result.value = cached?.page ?? null
    asOf.value = cached?.at ?? 0
    feed.value = null
    loading.value = false
    return
  }
  if (!silent) loading.value = true
  if (!silent) error.value = ''
  try {
    if (detail.value) {
      const itemId = detail.value.id,
        selected = selection
      const item = await rpc('bot.item', { itemId })
      if (current(id, n) && selection === selected && detail.value?.id === itemId)
        detail.value = item
    } else if (tab.value === 'notices') {
      const r = await rpc(
        'bot.notices',
        more && feed.value?.nextBefore ? { before: feed.value.nextBefore } : {},
      )
      if (current(id, n))
        feed.value =
          more && feed.value
            ? {
                ...r,
                notices: [
                  ...feed.value.notices,
                  ...r.notices.filter((x) => !feed.value.notices.some((p) => p.id === x.id)),
                ],
              }
            : r
    } else {
      const offset = more ? result.value?.nextOffset : null
      const r = await props.connection.board(id, {
        ...filters.value,
        ...(offset != null ? { offset } : {}),
      })
      if (current(id, n)) {
        result.value =
          more && result.value
            ? {
                ...r,
                items: [
                  ...result.value.items,
                  ...r.items.filter((i) => !result.value.items.some((p) => p.id === i.id)),
                ],
              }
            : r
        asOf.value = Date.now()
      }
    }
  } catch (e) {
    if (current(id, n)) error.value = botError(e)
  } finally {
    if (current(id, n)) loading.value = false
  }
}
function reset() {
  selection++
  detail.value = null
  form.value = ''
  result.value = null
  feed.value = null
  error.value = ''
  void refresh()
}
watch([session, tab, lane, source], reset, { immediate: true })
watch(
  () => props.online,
  () => void refresh(),
)
watch(
  () => props.initialTab,
  (value) => {
    tab.value = value === 'notices' ? 'notices' : 'board'
  },
)
onUnmounted(() => {
  disposed = true
  version++
  selection++
})
function openTab(target) {
  if (tab.value === target) reset()
  else tab.value = target
}
defineExpose({ refresh, openTab })
async function selectItem(id) {
  const s = session.value,
    n = ++selection
  error.value = ''
  form.value = ''
  if (!props.online) {
    detail.value = result.value?.items.find((i) => i.id === id) ?? null
    return
  }
  try {
    const v = await rpc('bot.item', { itemId: id })
    if (!disposed && session.value === s && n === selection) detail.value = v
  } catch (e) {
    if (!disposed && n === selection) error.value = botError(e)
  }
}
function begin(which) {
  form.value = which
  text.value = ''
  dateEnabled.value = which === 'snooze'
  const d = new Date(Date.now() + 86400000)
  date.value = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  time.value = '09:00'
}
async function action(fn) {
  if (busy.value || !props.online) return
  const s = session.value
  busy.value = true
  error.value = ''
  try {
    await fn(s)
    if (!disposed && s === session.value) {
      form.value = ''
      emit('changed')
      await refresh()
    }
  } catch (e) {
    if (!disposed && s === session.value) {
      await refresh()
      if (
        e?.code === 'bot_revision_changed' &&
        detail.value &&
        form.value &&
        !botChoices(detail.value).includes(form.value)
      )
        form.value = ''
      error.value = botError(e)
    }
  } finally {
    if (!disposed) busy.value = false
  }
}
function timeValue() {
  const t = new Date(date.value + 'T' + time.value + ':00').getTime()
  if (!Number.isFinite(t) || t <= Date.now()) throw new Error('bot_invalid_time')
  return t
}
async function decide(choice) {
  if (!detail.value) return
  const target = detail.value
  await action(async (s) => {
    const extra =
      choice === 'snooze'
        ? { remindAt: timeValue() }
        : choice === 'collaborate'
          ? { instructions: text.value.trim() }
          : {}
    const next = await props.connection.mutate(s, 'bot.decide', {
      itemId: target.id,
      revision: target.revision,
      choice,
      ...extra,
    })
    if (!disposed && session.value === s && detail.value?.id === target.id) detail.value = next
  })
}
async function add() {
  const title = text.value.trim()
  if (!title) return
  await action(async (s) => {
    await props.connection.mutate(s, 'bot.add', {
      title,
      ...(dateEnabled.value ? { remindAt: timeValue() } : {}),
    })
  })
}
async function notice(n, open) {
  const s = session.value
  await action(async () => {
    if (!n.read) await rpc('bot.readNotice', { noticeId: n.id })
    if (!disposed && s === session.value && open && n.itemId) await selectItem(n.itemId)
  })
}
async function office(item, files = false) {
  const s = session.value
  await action(async () => {
    const r = await rpc('bot.session', { itemId: item.id })
    if (!disposed && s === session.value) emit('session', { ...r, files })
  })
}
function show(choice) {
  if (choice === 'collaborate' || choice === 'snooze') begin(choice)
  else void decide(choice)
}
const stamp = (t) => new Date(t).toLocaleString()
</script>

<template>
  <view class="phone-bot">
    <view class="phone-bot-head"
      ><text v-if="home.workspaceName" class="section-title">{{ home.workspaceName }}</text>
      <picker
        v-if="homes?.length > 1"
        :range="homes"
        range-key="label"
        @change="emit('home', homes[Number($event.detail.value)])"
        ><button class="mini">切换工作区</button></picker
      >
      <button
        class="mini"
        :disabled="!online"
        @click="emit('session', { sessionId: session, title: '大狗 Bot' })"
      >
        主聊天
      </button>
    </view>
    <view class="phone-bot-tabs phone-bot-navigation"
      ><button
        :class="{ active: tab === 'board' }"
        :aria-pressed="tab === 'board'"
        @click="tab = 'board'"
      >
        <AppIcon name="tasks" />待办看板</button
      ><button
        :class="{ active: tab === 'notices' }"
        :aria-pressed="tab === 'notices'"
        @click="tab = 'notices'"
      >
        <AppIcon name="bell" />通知{{ feed?.unread ? ' · ' + feed.unread : '' }}</button
      ><button class="mini" :disabled="loading || !online" @click="refresh()">刷新</button></view
    >
    <text v-if="!online" class="muted">电脑离线{{ asOf ? ' · 缓存于 ' + stamp(asOf) : '' }}</text>
    <text v-if="error" class="error" role="alert">{{ error }}</text>
    <template v-if="detail">
      <view class="phone-bot-head"
        ><text class="section-title">{{ detail.title }}</text
        ><button class="mini" @click="reset">返回列表</button></view
      >
      <text v-if="detail.details !== detail.title" class="phone-bot-body">{{
        detail.details
      }}</text>
      <text v-if="detail.conversation" class="muted"
        >{{ detail.observedBy ? '微信桌面' : detail.account }} · {{ detail.conversation }}</text
      >
      <text v-for="(a, i) in detail.attachments" :key="a.sourceId || i" class="muted"
        >{{ a.name }} ·
        {{ a.supported === false ? '已记录文件名' : a.ready ? '原件已核验' : '待补文件' }}</text
      >
      <text v-if="detail.remindAt" class="muted">提醒 {{ stamp(detail.remindAt) }}</text>
      <text v-if="botItemStatus(detail)" class="muted">{{ botItemStatus(detail) }}</text>
      <text v-if="detail.question" class="phone-bot-body">{{ detail.question }}</text>
      <text v-if="detail.savedFiles?.length" class="muted"
        >已保存 · {{ detail.savedFiles.join('、') }}</text
      >
      <text v-if="detail.pendingFiles?.length" class="muted"
        >保存待核对 · {{ detail.pendingFiles.join('、') }}</text
      >
      <view class="phone-bot-tabs">
        <button
          v-for="c in botChoices(detail)"
          :key="c"
          :disabled="busy || !online"
          @click="show(c)"
        >
          {{ labels[c] }}
        </button>
        <button
          v-if="detail.sessionId && detail.reason !== 'waiting_attachment'"
          :disabled="busy || !online"
          @click="office(detail)"
        >
          打开办公会话
        </button>
        <button
          v-if="
            detail.taskId &&
            (detail.state === 'completed' || detail.reason === 'collaboration_ready')
          "
          :disabled="busy || !online"
          @click="office(detail, true)"
        >
          查看成果
        </button>
      </view>
    </template>
    <template v-else-if="tab === 'board'">
      <view class="phone-bot-head"
        ><input
          v-model="search"
          placeholder="搜索事项或附件"
          :maxlength="200"
          confirm-type="search"
          @confirm="reset"
        /><button class="mini" @click="reset">搜索</button
        ><button class="mini" :disabled="busy || !online" @click="begin('add')">新建</button></view
      >
      <picker
        :range="['全部来源', '本地', '微信']"
        @change="source = ['', 'local', 'wechat'][Number($event.detail.value)]"
        ><text class="muted"
          >来源 · {{ source === 'local' ? '本地' : source === 'wechat' ? '微信' : '全部' }}</text
        ></picker
      >
      <template v-if="result"
        ><text class="muted"
          >已完成 {{ result.completed }} / {{ result.total - result.dismissed }}</text
        ><progress :percent="percent" :stroke-width="5" activeColor="#328763"
      /></template>
      <view class="phone-bot-lanes"
        ><button v-for="l in BOT_LANES" :key="l" :class="{ active: lane === l }" @click="lane = l">
          {{ names[l] }}<text>{{ result?.counts?.[l] ?? '—' }}</text>
        </button></view
      >
      <button
        v-for="item in result?.items || []"
        :key="item.id"
        class="phone-bot-row"
        @click="selectItem(item.id)"
      >
        <text>{{ item.title }}</text
        ><text class="muted"
          >{{ item.source === 'wechat' ? '微信' : '本地'
          }}{{ item.remindAt ? ' · ' + stamp(item.remindAt) : '' }}</text
        >
        <text v-if="botItemStatus(item)" class="muted">{{ botItemStatus(item) }}</text>
      </button>
      <text v-if="result && !result.items.length" class="muted">此栏暂无事项</text>
      <button
        v-if="result?.nextOffset != null"
        class="mini"
        :disabled="loading || !online"
        @click="refresh(false, true)"
      >
        更多待办
      </button>
    </template>
    <template v-else>
      <view
        v-for="n in feed?.notices || []"
        :key="n.id"
        class="phone-notice"
        :class="{ unread: !n.read }"
        ><text>{{ n.title }}</text
        ><text class="muted">{{ stamp(n.dueAt) }}</text>
        <text v-if="n.body && n.body !== n.title" class="phone-bot-body">{{ n.body }}</text
        ><view class="phone-bot-tabs">
          <button v-if="!n.read" class="mini" :disabled="busy || !online" @click="notice(n, false)">
            标为已读</button
          ><button
            v-if="n.itemId"
            class="mini"
            :disabled="busy || !online"
            @click="notice(n, true)"
          >
            查看待办
          </button></view
        ></view
      >
      <text v-if="feed && !feed.notices.length" class="muted">暂无通知</text>
      <button
        v-if="feed?.nextBefore"
        class="mini"
        :disabled="loading || !online"
        @click="refresh(false, true)"
      >
        更早通知
      </button>
    </template>
    <view v-if="form" class="phone-bot-form">
      <input
        v-if="form === 'add' || form === 'collaborate'"
        v-model="text"
        :maxlength="4000"
        :placeholder="form === 'add' ? '待办事项' : '把哪部分交给 Bot？'"
      />
      <button v-if="form === 'add'" class="mini" @click="dateEnabled = !dateEnabled">
        {{ dateEnabled ? '清除提醒' : '设置提醒' }}
      </button>
      <view v-if="dateEnabled" class="phone-bot-tabs"
        ><picker mode="date" :value="date" @change="date = $event.detail.value"
          ><button class="mini">{{ date }}</button></picker
        ><picker mode="time" :value="time" @change="time = $event.detail.value"
          ><button class="mini">{{ time }}</button></picker
        ></view
      >
      <view class="phone-bot-tabs"
        ><button
          class="mini"
          :disabled="
            busy || !online || ((form === 'add' || form === 'collaborate') && !text.trim())
          "
          @click="form === 'add' ? add() : decide(form)"
        >
          确定</button
        ><button class="mini" @click="form = ''">取消</button></view
      >
    </view>
    <text v-if="loading" class="muted">正在同步…</text>
  </view>
</template>

<style scoped>
.phone-bot,
.phone-bot-form,
.phone-bot-row,
.phone-notice {
  display: flex;
  flex-direction: column;
  gap: 9px;
  min-width: 0;
}
.phone-bot {
  padding: 4px 16px 18px;
}
.phone-bot-head,
.phone-bot-tabs,
.phone-bot-lanes {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-wrap: wrap;
}
.phone-bot-head > .section-title,
.phone-bot-head > input {
  flex: 1;
  min-width: 0;
}
.phone-bot-tabs button,
.phone-bot-lanes button {
  font-size: 13px;
  padding: 4px 9px;
  border-radius: 8px;
  line-height: 1.6;
}
.phone-bot-tabs button.active,
.phone-bot-lanes button.active {
  background: var(--accent);
  color: var(--on-accent);
}
.phone-bot-lanes {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
}
.phone-bot-lanes button {
  display: flex;
  flex-direction: column;
  align-items: center;
  font-size: 12px;
  padding: 6px 2px;
}
.phone-bot-row,
.phone-notice {
  padding: 10px;
  text-align: start;
  align-items: flex-start;
  line-height: 1.5;
  overflow-wrap: anywhere;
  font-size: 14px;
}
.phone-bot-body {
  white-space: pre-wrap;
  overflow-wrap: anywhere;
}
.phone-bot-row,
.phone-notice {
  background: var(--surface-raised);
  border: 1px solid var(--border);
  border-radius: 10px;
}
.phone-notice.unread {
  border-inline-start: 3px solid var(--accent);
}
.phone-bot-form {
  padding: 10px 0;
}
.phone-bot-navigation {
  padding: 4px;
  border: 1px solid var(--border);
  border-radius: 14px;
  background: var(--surface);
}
.phone-bot-navigation button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  flex: 1;
  min-height: 34px;
}
.phone-bot-navigation .app-icon {
  width: 16px;
  height: 16px;
}
.phone-bot-navigation .mini {
  flex: 0 0 auto;
}
.phone-bot-navigation button.active {
  background: var(--accent-soft);
  color: var(--accent);
  font-weight: 650;
}
.phone-bot-row,
.phone-notice {
  border-radius: 14px;
  box-shadow: 0 2px 7px color-mix(in srgb, var(--text) 6%, transparent);
}
.phone-bot-lanes button {
  transition:
    background 0.18s,
    color 0.18s,
    transform 0.18s;
}
.phone-bot-lanes button:active,
.phone-bot-row:active {
  transform: scale(0.98);
}
.phone-bot-row,
.phone-notice,
.phone-bot-form {
  animation: phone-bot-appear 0.21s ease-out both;
}
@keyframes phone-bot-appear {
  from {
    opacity: 0;
    transform: translateY(4px);
  }
  to {
    opacity: 1;
    transform: none;
  }
}
@media (prefers-reduced-motion: reduce) {
  .phone-bot *,
  .phone-bot *::after {
    animation: none !important;
    transition: none !important;
  }
  .phone-bot-row:active,
  .phone-bot-lanes button:active {
    transform: none;
  }
}
</style>
