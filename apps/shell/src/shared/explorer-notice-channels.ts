// Keep sandboxed preloads self-contained. A shared Rollup chunk cannot be required in a sandbox.
export const EXPLORER_NOTICE_CHANNELS = {
  notices: 'explorer:results',
  action: 'explorer:result-action',
} as const
