<script setup>
import { onMounted, onUnmounted, ref } from 'vue'
const props = defineProps({
  client: { type: Object, required: true },
  session: { type: String, required: true },
  artifact: { type: Object, required: true },
})
const original = ref(''),
  pdf = ref(''),
  status = ref('正在读取成果…')
let alive = true
onMounted(async () => {
  try {
    const bytes = await props.client.readArtifact(props.session, props.artifact)
    if (!alive) return
    const isPdf = props.artifact.mime === 'application/pdf'
    original.value = URL.createObjectURL(
      new Blob([bytes], { type: isPdf ? 'application/pdf' : 'application/octet-stream' }),
    )
    if (isPdf) {
      pdf.value = original.value
      status.value = ''
      return
    }
    status.value = '电脑正在生成 PDF 预览…'
    const preview = await props.client.rpc('artifacts.preview', {
      sessionId: props.session,
      artifactId: props.artifact.id,
    })
    if (!alive) return
    const content = await props.client.readArtifact(props.session, preview)
    if (!alive) return
    pdf.value = URL.createObjectURL(new Blob([content], { type: 'application/pdf' }))
    status.value = ''
  } catch {
    if (alive)
      status.value = original.value
        ? '当前文件可下载原件查看。'
        : '成果读取失败，请返回成果列表后重试。'
  }
})
onUnmounted(() => {
  alive = false
  if (pdf.value && pdf.value !== original.value) URL.revokeObjectURL(pdf.value)
  if (original.value) URL.revokeObjectURL(original.value)
})
</script>
<template>
  <view class="web-office-preview">
    <view class="web-office-links">
      <a v-if="original" :href="original" :download="artifact.name">下载原文件</a>
      <a v-if="pdf" :href="pdf" target="_blank" rel="noopener">打开 PDF 预览</a>
    </view>
    <text v-if="status" class="muted" role="status">{{ status }}</text>
    <iframe
      v-if="pdf"
      :src="pdf"
      :title="artifact.name + ' 预览'"
      referrerpolicy="no-referrer"
    ></iframe>
  </view>
</template>
<style scoped>
.web-office-preview {
  display: flex;
  flex-direction: column;
  gap: 12px;
}
.web-office-links {
  display: flex;
  flex-wrap: wrap;
  gap: 16px;
}
.web-office-links a {
  color: var(--accent);
}
.web-office-preview iframe {
  width: 100%;
  height: 64vh;
  border: 1px solid var(--border);
  border-radius: 8px;
}
</style>
