import type { ScanPageResult } from '../shared/ipc'
import type { Op } from './edit-ops'

/** One undo step, shared with the existing blank-page and image save paths. */
export function scannedPageOps(
  scan: Extract<ScanPageResult, { ok: true }>,
  pageIndex: number,
  after: number | null,
  paper: { width: number; height: number },
  id: string,
): Op[] {
  const { image, width, height } = scan
  const ratio = Math.min(paper.width / width, paper.height / height)
  const x = Math.max(0, (paper.width - width * ratio) / 2)
  const y = Math.max(0, (paper.height - height * ratio) / 2)
  return [
    { op: 'insertBlankPage', pageIndex, after, width: paper.width, height: paper.height },
    {
      op: 'addImageEdit',
      id,
      input: {
        kind: 'insertImage',
        image,
        pageIndex,
        rect: [x, y, paper.width - x, paper.height - y],
        layer: 'belowText',
        rotate: 0,
      },
    },
  ]
}
