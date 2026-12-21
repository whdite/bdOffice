import { spawn } from 'node:child_process'
import { join } from 'node:path'

// One explicit utterance. Only the transcript returns to the editor.
// No persisted recording, network transport, or interpolation of user input.
const recognitionProgram = String.raw`
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$engine = $null
try {
  Add-Type -AssemblyName System.Speech
  $installed = [System.Speech.Recognition.SpeechRecognitionEngine]::InstalledRecognizers()
  $info = $installed | Where-Object { $_.Culture.TwoLetterISOLanguageName -eq $env:BDO_DICTATION_LANG } | Select-Object -First 1
  if ($null -eq $info) { $info = $installed | Select-Object -First 1 }
  if ($null -eq $info) { exit 2 }
  $engine = [System.Speech.Recognition.SpeechRecognitionEngine]::new($info)
  $engine.LoadGrammar([System.Speech.Recognition.DictationGrammar]::new())
  $engine.SetInputToDefaultAudioDevice()
  $engine.EndSilenceTimeoutAmbiguous = [TimeSpan]::FromSeconds(1.3)
  $result = $engine.Recognize([TimeSpan]::FromSeconds(7))
  if ($null -eq $result -or !$result.Text) { exit 3 }
  [Console]::Write($result.Text)
} catch { exit 4 }
finally { if ($null -ne $engine) { $engine.Dispose() } }
`

export function dictateLocally(language: string, signal: AbortSignal): Promise<string> {
  if (process.platform !== 'win32' || !process.env.SystemRoot) throw new Error('pet_no_speech')
  const executable = join(
    process.env.SystemRoot,
    'System32',
    'WindowsPowerShell',
    'v1.0',
    'powershell.exe',
  )
  signal.throwIfAborted()
  return new Promise((resolve, reject) => {
    const child = spawn(
      executable,
      ['-NoProfile', '-NonInteractive', '-Command', recognitionProgram],
      {
        windowsHide: true,
        shell: false,
        stdio: ['ignore', 'pipe', 'ignore'],
        env: {
          SystemRoot: process.env.SystemRoot,
          USERPROFILE: process.env.USERPROFILE,
          TEMP: process.env.TEMP,
          TMP: process.env.TMP,
          LOCALAPPDATA: process.env.LOCALAPPDATA,
          APPDATA: process.env.APPDATA,
          BDO_DICTATION_LANG: language.slice(0, 2).toLowerCase(),
        },
      },
    )
    let result = '',
      ended = false
    const finish = (error?: string) => {
      if (ended) return
      ended = true
      clearTimeout(timer)
      signal.removeEventListener('abort', cancel)
      if (error) reject(new Error(error))
      else resolve(result.trim())
    }
    const cancel = () => {
      child.kill()
      finish('pet_voice_cancelled')
    }
    const timer = setTimeout(() => {
      child.kill()
      finish('pet_voice_timeout')
    }, 25_000)
    signal.addEventListener('abort', cancel, { once: true })
    child.stdout.setEncoding('utf8')
    child.stdout.on('data', (value: string) => {
      if (result.length + value.length > 4000) {
        child.kill()
        finish('pet_voice_timeout')
        return
      }
      result += value
    })
    child.on('error', () => finish('pet_no_speech'))
    child.on('close', (code) =>
      finish(
        code === 2
          ? 'pet_no_speech'
          : code === 3
            ? 'pet_no_voice'
            : code !== 0
              ? 'pet_microphone'
              : result.trim()
                ? undefined
                : 'pet_no_voice',
      ),
    )
  })
}
