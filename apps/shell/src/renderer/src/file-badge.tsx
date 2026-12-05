import iconDocx from './assets/file-docx.svg'
import iconXlsx from './assets/file-xlsx.svg'
import iconPptx from './assets/file-pptx.svg'
import iconPdf from './assets/file-pdf.svg'
import iconMd from './assets/file-md.svg'
import iconHtml from './assets/file-html.svg'
import { capabilityForExtension } from '@genoffice/file-parse/file-types'

const FILE_ICONS: Record<string, string> = {
  docx: iconDocx,
  odt: iconDocx,
  ott: iconDocx,
  hwp: iconDocx,
  hwpx: iconDocx,
  xlsx: iconXlsx,
  xlsm: iconXlsx,
  ods: iconXlsx,
  ots: iconXlsx,
  pptx: iconPptx,
  odp: iconPptx,
  otp: iconPptx,
  pdf: iconPdf,
  md: iconMd,
  markdown: iconMd,
  html: iconHtml,
  htm: iconHtml,
}

export function FileBadge({ ext, size }: { ext: string; size: number }) {
  const cap = capabilityForExtension(ext)
  const icon =
    FILE_ICONS[ext] ??
    (cap.family === 'word'
      ? iconDocx
      : cap.family === 'sheet'
        ? iconXlsx
        : cap.family === 'slides'
          ? iconPptx
          : cap.family === 'text'
            ? iconMd
            : undefined)
  if (icon) {
    return <img src={icon} width={size} height={size} alt="" aria-hidden="true" />
  }
  if (cap.family === 'image')
    return (
      <svg width={size} height={size} viewBox="0 0 32 32" aria-hidden="true">
        <rect x="1" y="1" width="30" height="30" rx="7" fill="#397c96" />
        <rect x="6" y="7" width="20" height="18" rx="3" fill="#d9f2fa" />
        <circle cx="19.8" cy="12" r="2.3" fill="#e9a33d" />
        <path d="M8 22l6-8 4.8 5.2 2.4-2.9 3.8 5.7z" fill="#4a9c90" />
      </svg>
    )
  const label = ext ? ext[0].toUpperCase() : '?'
  return (
    <svg width={size} height={size} viewBox="0 0 32 32" aria-hidden="true">
      <rect width="32" height="32" rx="7.5" fill="#98a2b3" />
      <text
        x="16"
        y="16.5"
        textAnchor="middle"
        dominantBaseline="central"
        fill="#fff"
        fontSize={17}
        fontWeight="700"
        fontFamily="system-ui, -apple-system, 'Segoe UI', sans-serif"
      >
        {label}
      </text>
    </svg>
  )
}
