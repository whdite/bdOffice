<script setup>
import AppIcon from './AppIcon.vue'

defineProps({
  hostName: { type: String, required: true },
  online: Boolean,
  route: { type: String, required: true },
  remote: Boolean,
  loopback: Boolean,
  relayOnly: Boolean,
  reconnecting: Boolean,
  locked: Boolean,
  pendingCount: Number,
  diagnostics: Object,
  lightMode: Boolean,
  pushStatus: String,
  theme: String,
  largeText: Boolean,
  version: String,
})
defineEmits([
  'probe',
  'light',
  'route',
  'disconnect',
  'outbox',
  'push',
  'appearance',
  'font',
  'about',
  'licenses',
])
const themes = [
  { value: 'system', label: '跟随系统' },
  { value: 'light', label: '浅色' },
  { value: 'dark', label: '深色' },
]
</script>

<template>
  <view class="preferences">
    <view class="pref-layout">
      <view class="pref-column">
        <view>
          <text class="pref-heading">电脑连接</text>
          <view class="pref-panel">
            <view class="pref-device">
              <view class="pref-computer"><AppIcon name="computer" /></view>
              <view class="pref-identity">
                <text class="pref-name">{{ hostName }}</text>
                <text class="pref-caption">{{
                  online ? '任务由电脑执行' : '离线时保留待发请求'
                }}</text>
              </view>
              <text
                class="pref-status"
                :class="{ connected: online && !reconnecting }"
                role="status"
              >
                {{ route }}
              </text>
            </view>
            <template v-if="remote">
              <view class="pref-field">
                <AppIcon name="signal" />
                <text>连接方式</text>
              </view>
              <view class="pref-choice" role="group" aria-label="连接方式">
                <button
                  :disabled="locked"
                  :aria-pressed="!relayOnly"
                  :class="{ chosen: !relayOnly }"
                  @click="$emit('route', false)"
                >
                  自动选择
                </button>
                <button
                  :disabled="locked"
                  :aria-pressed="relayOnly"
                  :class="{ chosen: relayOnly }"
                  @click="$emit('route', true)"
                >
                  仅加密中继
                </button>
              </view>
              <text class="pref-help">
                {{
                  loopback
                    ? '当前使用本机调试地址。跨网连接需在电脑配置可访问的 HTTPS 服务并重新配对。'
                    : relayOnly
                      ? '已选择加密中继，可随时切回自动选择。'
                      : '优先直连，失败时自动切换中继。网络受限时可选仅加密中继。'
                }}
              </text>
            </template>
            <view class="pref-field">
              <AppIcon name="signal" />
              <text>最近检测</text>
              <text class="pref-detail">{{
                diagnostics?.checked ? new Date(diagnostics.checked).toLocaleTimeString() : '未检测'
              }}</text>
            </view>
            <text class="pref-help" v-if="diagnostics?.note" role="status">
              {{ diagnostics.note
              }}{{ diagnostics.latency != null ? ' · ' + diagnostics.latency + ' ms' : ''
              }}{{ diagnostics.retries ? ' · 第 ' + diagnostics.retries + ' 次重试' : '' }}
            </text>
            <view class="pref-actions">
              <button :disabled="locked" @click="$emit('probe')">
                <AppIcon name="refresh" />{{
                  reconnecting ? '正在重连…' : online ? '检测连接' : '重新连接'
                }}
              </button>
              <button class="pref-disconnect" @click="$emit('disconnect')">更换或断开电脑</button>
            </view>
          </view>
        </view>
        <view>
          <text class="pref-heading">消息</text>
          <view class="pref-panel">
            <button
              class="pref-row"
              role="switch"
              :aria-checked="lightMode"
              @click="$emit('light', !lightMode)"
            >
              <AppIcon name="refresh" /><text>省电同步</text>
              <text class="pref-detail">{{ lightMode ? '已开启' : '已关闭' }}</text>
            </button>
            <text class="pref-help">降低空闲时的刷新频率。返回前台时立即检查更新。</text>
            <button class="pref-row" @click="$emit('outbox')">
              <AppIcon name="inbox" />
              <text>待发与回执</text>
              <text class="pref-detail" :class="{ waiting: pendingCount }">{{
                pendingCount ? pendingCount + ' 条待处理' : '没有待发请求'
              }}</text>
              <AppIcon name="chevron" />
            </button>
            <button v-if="remote" class="pref-row" @click="$emit('push')">
              <AppIcon name="bell" /><text>任务推送</text>
              <AppIcon name="chevron" />
            </button>
            <text v-if="pushStatus" class="pref-help" role="status">{{ pushStatus }}</text>
          </view>
        </view>
      </view>
      <view class="pref-column">
        <view>
          <text class="pref-heading">外观</text>
          <view class="pref-panel">
            <view class="pref-field"><AppIcon name="sun" /><text>主题</text></view>
            <view class="pref-themes" role="group" aria-label="主题">
              <button
                v-for="item in themes"
                :key="item.value"
                :aria-pressed="theme === item.value"
                :class="{ chosen: theme === item.value }"
                @click="$emit('appearance', item.value)"
              >
                <view class="theme-sample" :class="item.value" aria-hidden="true">
                  <view class="sample-bar" /><view class="sample-lines" />
                </view>
                <text>{{ item.label }}</text>
              </button>
            </view>
            <view class="pref-field"
              ><AppIcon name="font" /><text>对话字号</text
              ><text class="pref-detail">含文件正文</text></view
            >
            <view class="pref-choice pref-size" role="group" aria-label="对话字号">
              <button
                :class="{ chosen: !largeText }"
                :aria-pressed="!largeText"
                @click="$emit('font', false)"
              >
                标准
              </button>
              <button
                :class="{ chosen: largeText }"
                :aria-pressed="largeText"
                @click="$emit('font', true)"
              >
                大
              </button>
            </view>
          </view>
        </view>
        <view>
          <text class="pref-heading">关于</text>
          <view class="pref-panel">
            <button class="pref-row" @click="$emit('about')">
              <AppIcon name="info" /><text>关于 AI 大狗</text>
              <text class="pref-detail">{{ version }}</text
              ><AppIcon name="chevron" />
            </button>
            <button class="pref-row" @click="$emit('licenses')">
              <AppIcon name="book" /><text>开源致谢</text><AppIcon name="chevron" />
            </button>
          </view>
        </view>
      </view>
    </view>
  </view>
</template>

<style scoped>
.preferences {
  container-type: inline-size;
  width: 100%;
  max-width: 960px;
  margin: 0 auto;
}
.pref-layout,
.pref-column {
  display: grid;
  align-content: start;
  grid-template-columns: minmax(0, 1fr);
  gap: 16px;
}
.pref-layout {
  padding: 6px 16px max(28px, env(safe-area-inset-bottom));
}
.pref-heading {
  display: block;
  font-size: 14px;
  color: var(--text-muted);
  font-weight: 600;
  margin: 0 0 8px 6px;
}
.pref-panel {
  padding: 0 16px;
  border-radius: 19px;
  border: 1px solid var(--border);
  background: var(--surface-raised);
  overflow: hidden;
}
.pref-device,
.pref-field,
.preferences .pref-row,
.pref-actions,
.pref-actions button,
.pref-status {
  display: flex;
  align-items: center;
  gap: 10px;
}
.pref-device {
  padding: 15px 0 13px;
  border-bottom: 1px solid var(--border);
}
.pref-computer {
  flex: none;
  display: grid;
  place-items: center;
  border-radius: 13px;
  background: var(--accent-soft);
  color: var(--accent);
  width: 44px;
  height: 44px;
}
.pref-identity {
  flex: 1;
  min-width: 0;
}
.pref-name,
.pref-caption,
.pref-help {
  display: block;
  overflow-wrap: anywhere;
}
.pref-name {
  font-size: 16px;
  font-weight: 650;
  line-height: 1.4;
}
.pref-caption,
.pref-help,
.pref-detail {
  font-size: 12px;
  line-height: 1.55;
  color: var(--text-faint);
}
.pref-caption {
  margin-top: 3px;
}
.pref-status {
  flex-shrink: 0;
  gap: 5px;
  background: var(--warning-soft);
  color: var(--warning);
  padding: 5px 9px;
  font-size: 12px;
  line-height: 1.35;
  font-weight: 550;
  border-radius: 15px;
}
.pref-status.connected {
  background: color-mix(in srgb, var(--success) 10%, var(--surface-raised));
  color: var(--success);
}
.pref-status::before {
  content: '';
  height: 6px;
  width: 6px;
  border-radius: 50%;
  background: currentColor;
}
.pref-help {
  padding: 9px 1px 13px;
  color: var(--text-muted);
}
.pref-field,
.preferences .pref-row {
  min-height: 48px;
  padding: 0;
  background: transparent;
  line-height: 1.4;
  text-align: left;
  font-size: 15px;
  font-weight: 500;
}
.preferences .pref-row {
  width: 100%;
  border-radius: 0;
}
.pref-row + .pref-row {
  border-top: 1px solid var(--border);
}
.pref-row > :nth-child(2),
.pref-field > :nth-child(2) {
  flex: 1;
  min-width: 0;
}
.pref-field .app-icon,
.pref-row .app-icon {
  height: 19px;
  width: 19px;
  color: var(--accent);
}
.pref-row .app-icon:last-child {
  color: var(--text-faint);
  width: 16px;
  height: 16px;
}
.pref-detail.waiting {
  color: var(--warning);
}
.pref-actions {
  border-top: 1px solid var(--border);
  padding: 11px 0;
  gap: 9px;
}
.pref-actions button {
  min-height: 42px;
  flex: 1;
  padding: 8px 4px;
  justify-content: center;
  gap: 5px;
  color: var(--accent);
  font-size: 13px;
  font-weight: 550;
  background: var(--accent-soft);
  border-radius: 11px;
}
.pref-actions .app-icon {
  width: 16px;
  height: 16px;
}
.pref-actions .pref-disconnect {
  color: var(--text-muted);
  background: var(--hover);
}
.pref-choice,
.pref-themes {
  display: flex;
  gap: 6px;
}
.pref-choice {
  padding: 4px;
  border-radius: 13px;
  background: var(--hover);
}
.pref-choice button,
.pref-themes button {
  flex: 1;
  min-width: 0;
  min-height: 38px;
  padding: 7px 3px;
  background: transparent;
  color: var(--text-muted);
  font-size: 14px;
  line-height: 1.4;
  border-radius: 10px;
}
.pref-choice button.chosen {
  font-weight: 600;
  background: var(--surface-raised);
  color: var(--accent);
  box-shadow: 0 1px 4px var(--shadow);
}
.pref-size {
  margin-bottom: 16px;
}
.pref-size button:last-child {
  font-size: 17px;
}
.pref-themes {
  gap: 9px;
  padding-bottom: 15px;
  border-bottom: 1px solid var(--border);
}
.pref-themes button {
  font-size: 12px;
  padding: 8px 6px;
  border: 1px solid var(--border);
  border-radius: 11px;
}
.pref-themes button.chosen {
  background: var(--accent-soft);
  border-color: var(--accent);
  color: var(--accent);
  font-weight: 600;
}
.theme-sample {
  position: relative;
  margin: 0 auto 6px;
  width: 54px;
  height: 34px;
  border: 1px solid #98a4c166;
  border-radius: 6px;
  background: #eef2fc;
  overflow: hidden;
  --sample: #fff;
  --stroke: #a7b7dc;
}
.theme-sample.dark {
  background: #2d354b;
  --stroke: #7d8db7;
  --sample: #495575;
}
.theme-sample.system {
  background: linear-gradient(90deg, #eef2fc 50%, #2d354b 50%);
  --stroke: linear-gradient(90deg, #a7b7dc 30%, #8192bd 30%);
  --sample: linear-gradient(90deg, #fff 30%, #495575 30%);
}
.sample-bar {
  position: absolute;
  left: 5px;
  top: 7px;
  width: 10px;
  height: 4px;
  background: #748bd2;
  border-radius: 3px;
}
.sample-lines {
  position: absolute;
  inset: 4px 4px 4px 16px;
  background: var(--sample);
  border-radius: 3px;
}
.sample-lines::before,
.sample-lines::after {
  position: absolute;
  content: '';
  top: 6px;
  left: 5px;
  right: 5px;
  height: 3px;
  border-radius: 2px;
  background: var(--stroke);
}
.sample-lines::after {
  top: 13px;
  right: 11px;
  opacity: 0.6;
}
@container (min-width:700px) {
  .pref-layout {
    grid-template-columns: repeat(2, minmax(0, 1fr));
    padding: 10px 24px 32px;
    gap: 20px;
  }
}
@container (max-width:350px) {
  .pref-panel {
    padding: 0 11px;
  }
  .pref-themes {
    gap: 5px;
  }
  .pref-status {
    padding: 4px 6px;
    font-size: 11px;
  }
  .pref-actions button {
    font-size: 12px;
  }
}
</style>
