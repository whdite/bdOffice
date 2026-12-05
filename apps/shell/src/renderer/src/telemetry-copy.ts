export const TELEMETRY_PREFERENCE_CHANGED = 'bigdog:telemetry-preference-changed'
export function telemetryCopy(lang: string) {
  const zh = /^zh/i.test(lang)
  return zh
    ? {
        title: '一起改善大狗 Office',
        intro: '先了解两类统计。基础统计与可选改善计划彼此独立。',
        basic: '版本基础统计',
        basicDesc:
          '每个正式版本首次运行成功上报一次。使用按版本派生的随机安装标识去重，只记录操作系统大版本、架构、CPU 系列、核心数与内存档位。基础统计独立于改善计划开关。',
        plan: '加入体验改善计划（可选）',
        planDesc:
          '加入后，每次启动上报设备档位、系统地区设置（国家/地区级估计）、服务器接收时间及最近 7 日的错误分类计数。默认不加入，可随时在设置中关闭。',
        privacy:
          '仅发送到大狗 Office 官网。不收集硬件序列号、精确地址、账号、文件名、文档内容、提示词、原始日志或错误堆栈。',
        dev: '本构建不会发送统计数据，仅保存你的设置选择。',
        continue: '继续使用',
        failed: '保存选择失败，请重试。',
        once: '每版本一次',
        off: '未加入',
        on: '已加入',
      }
    : {
        title: 'Help improve BigDog Office',
        intro: 'Two independent kinds of statistics are described below.',
        basic: 'Basic version statistics',
        basicDesc:
          'Reported once per official version after a successful first launch. A version-scoped random installation pseudonym deduplicates coarse OS generation, architecture, CPU family, core-count and memory buckets. This is independent of the optional experience plan.',
        plan: 'Join the experience improvement plan (optional)',
        planDesc:
          'If you join, each launch reports the same device buckets, an approximate system country/region preference, server receipt time and error-category counts from the preceding seven days. Off by default; turn it off anytime in Settings.',
        privacy:
          'Sent only to the BigDog Office website. No hardware serials, precise location, accounts, filenames, document content, prompts, raw logs or stack traces.',
        dev: 'This build does not send statistics; it only saves your preference.',
        continue: 'Continue',
        failed: 'Could not save your choice. Try again.',
        once: 'Once per version',
        off: 'Not joined',
        on: 'Joined',
      }
}
