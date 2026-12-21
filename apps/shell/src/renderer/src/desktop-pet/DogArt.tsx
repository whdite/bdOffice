import { useId } from 'react'
import type { PetPose } from '../../../shared/desktop-pet-api'
import './dog-art.css'

// Original articulated artwork. The neutral ink and coat colours belong to the character.
const ink = '#804c26'
const coat = '#ffcb47'
const cream = '#ffebc7'
const dark = '#282421'
const teal = '#348d80'
const coral = '#ec7864'

// Keep the paper grain on a tiny tile. No filter runs on the moving character.
function Pencil({ id }: { id: string }) {
  return (
    <defs>
      <filter
        id={id + '-grain'}
        colorInterpolationFilters="sRGB"
        x="0"
        y="0"
        width="100%"
        height="100%"
      >
        <feTurbulence type="fractalNoise" baseFrequency=".78" numOctaves="2" stitchTiles="stitch" />
        <feColorMatrix values="3 0 0 0 -1  3 0 0 0 -1  3 0 0 0 -1  0 0 0 0 1" />
      </filter>
      {Object.entries({ ink, coat, cream }).map(([name, color]) => (
        <pattern
          key={name}
          id={id + '-' + name}
          width="28"
          height="28"
          patternUnits="userSpaceOnUse"
          stroke="none"
          fill={color}
        >
          <rect x="-1" y="-1" width="30" height="30" />
          <rect
            width="28"
            height="28"
            filter={'url(#' + id + '-grain)'}
            opacity={name === 'ink' ? 0.095 : 0.04}
          />
        </pattern>
      ))}
    </defs>
  )
}

function Spark({ x, y, size, color }: { x: number; y: number; size: number; color: string }) {
  return (
    <g transform={'translate(' + x + ' ' + y + ') scale(' + size / 20 + ')'}>
      <path
        className="pet-spark"
        d="M0-10 Q1-2 9 0 Q1 2 0 10 Q-2 2-9 0 Q-2-2 0-10Z"
        fill={color}
        stroke={color}
        strokeWidth="2"
      />
    </g>
  )
}

function PawMark() {
  return (
    <g fill="currentColor" stroke="none">
      <ellipse cx="-5.4" cy="-1" rx="1.8" ry="2.5" transform="rotate(-26 -5.4 -1)" />
      <ellipse cx="-2" cy="-5" rx="1.9" ry="2.5" transform="rotate(-12 -2 -5)" />
      <ellipse cx="2.6" cy="-5" rx="1.9" ry="2.5" transform="rotate(12 2.6 -5)" />
      <ellipse cx="5.8" cy="-.8" rx="1.8" ry="2.5" transform="rotate(26 5.8 -.8)" />
      <path d="M-4.8 4C-4.6 2-2.2-.2 0-.6C2.3-.6 4.7 2 4.9 4C5.3 7 2 6 0 5.7C-2 5.6-5.2 7-4.8 4Z" />
    </g>
  )
}

function Face({ pose, bib, short = false }: { pose: PetPose; bib: string; short?: boolean }) {
  const rest = pose === 'sleep'
  const reading = ['read', 'write', 'carry', 'message', 'verify', 'pause'].includes(pose)
  const celebrate = pose === 'done'
  const worried = pose === 'error'
  return (
    <g className="pet-head">
      {/* The lower edge stays open so the cheek flows directly into the bib. */}
      <path
        d="M65 95C50 89 39 79 40 62C40 51 47 46 62 46
          Q66 34 79 29C83 18 88 11 94 12Q102 12 107 26
          Q118 25 130 31C136 25 143 20 148 25Q154 30 152 44
          C172 59 171 83 151 99"
      />
      <path
        d={
          short
            ? 'M43 62C44 53 51 49 64 48Q91 61 121 57C146 56 158 79 142 94Q107 120 63 95C49 89 41 78 43 62Z'
            : `M43 62C44 53 51 49 64 48Q91 61 121 57
          C146 56 158 79 142 94C134 102 119 102 124 117
          C126 123 132 122 127 132L86 143L63 95C49 89 41 78 43 62Z`
        }
        fill={bib}
        stroke="none"
      />
      <path
        d={short ? 'M40 62C39 78 50 89 64 95Q97 116 135 99' : 'M40 62C39 78 50 89 64 95'}
        fill="none"
        strokeWidth="5"
      />
      <path d="M103 26 Q108 25 112 26" strokeWidth="4" fill="none" />
      <path d="M129 32 Q131 30 134 28" strokeWidth="4" fill="none" />
      {rest || celebrate ? (
        <g fill="none" strokeWidth="4.5">
          <path
            d={
              rest
                ? 'M67 51Q77 62 89 54M98 55Q110 66 123 57'
                : 'M67 52Q77 38 89 53M99 55Q110 40 123 56'
            }
          />
        </g>
      ) : (
        <>
          <g className="pet-eyes" strokeWidth="4.6">
            <ellipse cx="79" cy="50" rx="15.9" ry="14.4" fill="#fffefd" stroke="none" />
            <ellipse cx="111" cy="55" rx="17.2" ry="15" fill="#fffefd" stroke="none" />
            <g className="pet-pupils" fill={dark} stroke="none">
              <circle cx="83.7" cy={reading ? 54.2 : 51.6} r="8.2" />
              <circle cx="116" cy={reading ? 59.3 : 56.5} r="8.7" />
            </g>
            {/* Re-ink the rims over the pupils so the moving gaze is tucked under the lids. */}
            <g fill="none">
              <ellipse cx="79" cy="50" rx="15.9" ry="14.4" />
              <ellipse cx="111" cy="55" rx="17.2" ry="15" />
            </g>
          </g>
          <path
            className="pet-lids"
            d="M67 50Q78 58 90 52M99 54Q110 62 124 56"
            fill="none"
            strokeWidth="4.4"
          />
        </>
      )}
      <circle cx="45" cy="54.5" r="11.2" fill={dark} stroke="none" />
      {worried && (
        <path d="M76 31Q82 31 87 26M106 32Q112 37 119 36" fill="none" strokeWidth="3.5" />
      )}
      <g strokeWidth="4.2" fill="none">
        {worried ? (
          <path d="M86 87Q98 76 112 84" />
        ) : rest ? (
          <path d="M86 81Q95 86 101 79" />
        ) : celebrate ? (
          <>
            <path d="M80 75Q100 85 122 72C124 98 91 105 80 75Z" fill="#ba554b" />
            <path d="M90 86Q101 81 115 86Q102 98 90 86Z" fill="#ff9996" stroke="none" />
          </>
        ) : pose === 'drag' || pose === 'reply' ? (
          <ellipse cx="98" cy="82" rx="6.5" ry="7" fill="#d3675c" />
        ) : (
          <path d="M84 79 C90 90 110 89 120 80 M126 73 C119 75 118 84 124 86" />
        )}
      </g>
    </g>
  )
}

function LowPose({ pose, bib }: { pose: PetPose; bib: string }) {
  if (pose === 'peek')
    return (
      <g>
        <g className="pet-peek">
          <path d="M54 141Q39 93 91 86Q155 72 154 141Z" />
          <g transform="translate(2 18)">
            <Face pose={pose} bib={bib} short />
          </g>
        </g>
        <path
          d="M20 128H176V165Q176 173 165 173H31Q20 173 20 165Z"
          fill="#9dd0d2"
          strokeWidth="4"
        />
        <path d="M25 138H171" stroke="#d2eff0" strokeWidth="3" />
        <path d="M35 128C35 108 66 107 66 127C66 146 35 146 35 128ZM123 128C122 108 154 107 155 127C156 146 124 146 123 128Z" />
        <path d="M47 140L47 134M55 140V134M135 140V134M143 139V134" strokeWidth="3" />
        <g color="#f7fffa" transform="translate(94 155) scale(1.45)">
          <PawMark />
        </g>
      </g>
    )
  const stretch = pose === 'stretch'
  return (
    <g>
      <g className="pet-low-tail" transform={stretch ? 'translate(0 -28)' : undefined}>
        <path d="M148 120C172 128 161 97 175 99C193 100 189 139 155 140Z" />
        <path d="M167 125Q175 124 176 119" fill="none" strokeWidth="3.5" />
      </g>
      <path
        d={
          stretch
            ? 'M64 119C86 102 115 60 146 69C174 77 172 102 162 121L173 155C182 178 140 181 144 163L138 137C118 160 90 171 65 166Z'
            : 'M49 162C61 94 163 83 168 131Q185 174 122 174H68Z'
        }
      />
      {!stretch && <path d="M146 145Q161 147 159 162Q158 177 128 173C114 171 118 155 132 154" />}
      <g className="pet-low-face">
        <g transform={stretch ? 'translate(-13 46) scale(.86)' : 'translate(-15 54) scale(.87)'}>
          <Face pose={stretch ? 'sleep' : 'lie'} bib={bib} short />
        </g>
      </g>
      <path
        d={
          stretch
            ? 'M75 142Q44 150 27 147C8 145 6 171 28 171H69M109 137C93 151 74 151 60 151C40 152 38 175 59 175Q111 178 123 154'
            : 'M64 142C41 135 22 141 20 155C17 179 55 175 73 169M120 145C92 139 72 145 70 158C65 181 117 178 130 160'
        }
      />
      <path d="M33 167V161M44 169V163M83 172V165M95 173V166" fill="none" strokeWidth="3.2" />
    </g>
  )
}

function MovingFeet() {
  return (
    <>
      <path className="pet-step-left" d="M64 145L60 154C35 161 48 180 73 175Q84 174 90 151Z" />
      <path
        className="pet-step-right"
        d="M114 147Q102 171 114 175C133 181 158 170 137 156L137 146Z"
      />
    </>
  )
}

function RaisedPaws() {
  return (
    <g className="pet-raised">
      <path className="pet-arm-left" d="M61 101C46 102 35 81 23 85C6 94 28 114 47 120" />
      <path className="pet-arm-right" d="M145 103C159 101 170 80 181 88C194 101 171 117 154 121" />
    </g>
  )
}

function LeftPaw({ pose }: { pose: PetPose }) {
  if (pose === 'wave')
    return (
      <>
        <g className="pet-wave-paw">
          <path d="M54 94C45 79 31 77 25 88C19 101 33 112 46 117" />
          <path d="M13 75L22 79M21 65L26 72" stroke="#efa133" strokeWidth="4.8" fill="none" />
        </g>
        <path d="M55 90Q49 96 44 106L46 112Q51 101 62 95Z" stroke="none" />
      </>
    )
  if (
    !['idle', 'think', 'error', 'land', 'listen', 'send', 'scratch', 'walk', 'voice'].includes(pose)
  )
    return null
  const paw = 'M57 96C45 98 31 110 33 122C34 134 48 135 55 125Q60 119 57 111'
  return (
    <g className="pet-arm-left">
      <path d={paw + 'Q54 105 61 96Z'} stroke="none" />
      <path d={paw} fill="none" />
      <path d="M57 117L53 116M55 124L51 122" strokeWidth="2.6" />
    </g>
  )
}

function Forepaws({ pose }: { pose: PetPose }) {
  if (['idle', 'wave', 'verify', 'land', 'walk'].includes(pose))
    return (
      <path
        className="pet-arm-right"
        d="M136 107C123 111 114 122 121 132C126 139 139 136 147 124"
      />
    )
  if (pose === 'scratch')
    return (
      <g className="pet-scratch-paw">
        <path d="M145 137C164 127 167 100 158 83C160 70 145 66 139 76C131 86 137 94 144 99Q146 112 132 118" />
        <path d="M141 74L144 81M151 74V80" strokeWidth="3" />
      </g>
    )
  if (pose === 'listen')
    return (
      <g className="pet-listen">
        <path d="M148 128C163 118 166 108 162 91C165 83 158 76 150 81C139 84 140 96 145 103Q144 112 133 114" />
        <path d="M145 89L151 92M144 96L150 98" strokeWidth="2.7" />
      </g>
    )
  if (pose === 'think')
    return (
      <g className="pet-arm-right">
        <path d="M144 120C135 139 114 132 105 116C93 116 88 105 95 98C103 91 116 98 118 106Q126 115 134 107" />
        <path d="M94 104L100 105M96 111L100 110" strokeWidth="2.8" />
      </g>
    )
  if (pose === 'error')
    return (
      <path
        className="pet-arm-right"
        d="M137 108C119 113 111 131 120 138C129 145 142 136 147 126"
      />
    )
  if (pose === 'sleep')
    return (
      <g>
        <path d="M47 111C40 141 69 148 84 131C90 124 84 112 74 116Q62 121 58 115" />
        <path d="M130 112Q121 120 104 118C91 117 85 131 97 137C112 143 133 138 140 127" />
      </g>
    )
  return null
}

function DesktopProp({ pose }: { pose: PetPose }) {
  if (pose === 'write')
    return (
      <g strokeWidth="4">
        <path d="M108 143H139L147 150H110Z" fill="#8a9fae" />
        <path
          d="M48 149H146Q151 149 149 154Q148 160 141 160H47Q40 160 39 154Q38 149 48 149Z"
          fill="#adc1d1"
        />
        <path
          className="pet-tapping"
          d="M145 119C142 125 136 127 128 126C109 123 106 138 115 143Q136 151 151 134"
        />
        <path d="M49 150L33 112Q31 106 38 106H100Q106 106 108 112L121 150Z" fill="#b1cee1" />
        <path d="M43 113H99" stroke="#e7f6ff" strokeWidth="2.8" />
        <g color="#4f788f" transform="translate(79 129) scale(1.36)">
          <PawMark />
        </g>
      </g>
    )
  if (pose === 'read')
    return (
      <g strokeWidth="3.8">
        <path
          d="M38 104Q66 102 94 115Q117 99 148 101L141 149Q116 149 96 161Q69 150 47 150Z"
          fill="#8cb9d9"
        />
        <path d="M45 98Q73 99 94 113Q112 98 141 95L139 108L94 126L48 111Z" fill="#fff9eb" />
        <path d="M38 105L94 121L148 102L141 149Q116 150 96 161Q69 150 47 150Z" fill="#a6c9e1" />
        <path d="M94 122L96 159" strokeWidth="3" />
        <path d="M68 115L81 119L82 137L75 131L70 134Z" fill={coral} strokeWidth="2.3" />
        <path d="M44 116C29 111 24 133 36 140Q53 148 56 132Q58 119 44 116Z M145 114C161 110 166 133 152 138C141 143 131 135 133 126Q134 117 145 114Z" />
        <path d="M53 127L49 126M54 134L50 133M135 125L139 124M136 132L140 131" strokeWidth="2.7" />
      </g>
    )
  if (pose === 'carry' || pose === 'wait')
    return (
      <g transform="rotate(-6 96 132)" strokeWidth="3.8">
        {pose === 'carry' ? (
          <>
            <path
              d="M45 155L39 113Q39 108 46 108H70L80 114H133Q138 114 138 123L141 156Z"
              fill="#ef9b47"
            />
            <rect x="55" y="104" width="72" height="41" rx="4" fill="#fff9eb" />
            <path d="M69 113H108" stroke="#c59d75" strokeWidth="3" />
            <path d="M46 156L52 124Q53 120 58 120H145Q151 120 149 127L141 156Z" fill="#60b5a4" />
            <g color="#fff9eb" transform="translate(96 138) scale(1.23)">
              <PawMark />
            </g>
          </>
        ) : (
          <>
            <rect x="54" y="101" width="79" height="60" rx="8" fill="#fff8e4" />
            <rect x="77" y="97" width="33" height="12" rx="4" fill={teal} />
            <path d="M73 122H116M73 132H104M73 142H98" stroke="#d6ad77" strokeWidth="3" />
          </>
        )}
        <path d="M54 121C40 115 33 124 35 135Q38 147 53 145C67 142 68 126 54 121Z M134 120C148 115 157 128 152 137Q148 147 134 145C119 145 118 126 134 120Z" />
        <path d="M61 132L56 131M125 132L131 131" strokeWidth="2.8" />
      </g>
    )
  return null
}

/** Props stay attached to the paws; the gaze, ears and signals move independently. */
function SignalProp({ pose }: { pose: PetPose }) {
  if (pose === 'voice')
    return (
      <g strokeWidth="4">
        <g transform="rotate(12 108 127)">
          <rect x="100" y="106" width="17" height="46" rx="7" fill="#79acb3" />
          <rect x="94" y="88" width="29" height="36" rx="14" fill="#ecf8fe" />
          <path d="M96 102H106M95 110H105" strokeWidth="3" />
        </g>
        <path d="M135 116C124 123 117 123 107 124C87 125 85 144 106 146Q139 151 149 132" />
        <g stroke={teal}>
          <path className="pet-sound-one" d="M66 116V126" />
          <path className="pet-sound-two" d="M76 112V130" />
          <path className="pet-sound-one" d="M86 116V126" />
        </g>
      </g>
    )
  if (pose === 'verify')
    return (
      <g className="pet-lens" strokeWidth="4">
        <path d="M67 97L48 136" strokeWidth="14" />
        <path d="M67 97L48 136" strokeWidth="6" stroke="#dc9c56" />
        <circle cx="74" cy="80" r="24" fill="#ffe2ab" />
        <circle cx="74" cy="80" r="17.5" fill="#afdcef" strokeWidth="3" />
        <path d="M63 80Q64 71 73 70" stroke="#fff" fill="none" strokeWidth="4" />
        <path d="M53 111C39 106 29 116 34 127C38 138 54 139 60 130Q66 118 53 111Z" />
        <path d="M59 120L54 119M60 127L55 126" strokeWidth="2.6" />
      </g>
    )
  if (pose === 'send')
    return (
      <g strokeWidth="4">
        <path d="M111 146C119 122 142 122 149 136C154 147 137 154 121 153" />
        <g className="pet-plane">
          <path d="M126 137H149M137 145H158" fill="none" stroke="#7eb7c6" strokeWidth="3.8" />
          <path d="M31 98L119 118L93 132L84 155L64 133L47 139Z" fill="#a7cde4" />
          <path d="M31 98L87 129L84 155L64 133L47 139Z" fill="#fffdf5" />
          <path d="M31 98L64 133L84 155L61 144Z" fill="#7dabc6" />
        </g>
      </g>
    )
  if (
    pose === 'message' ||
    pose === 'reply' ||
    pose === 'remind' ||
    pose === 'pause' ||
    pose === 'coffee'
  )
    return (
      <g strokeWidth="4" className={pose === 'coffee' ? 'pet-sip' : undefined}>
        {pose === 'message' && (
          <g className="pet-letter">
            <rect x="51" y="103" width="87" height="55" rx="8" fill="#94c4e4" />
            <path d="M54 154L91 123Q94 120 98 123L135 154" fill="#bbdbed" />
            <path
              d="M52 108Q53 103 59 103H130Q137 103 137 108L100 134Q95 138 89 134Z"
              fill="#fff8e4"
            />
            <circle cx="136" cy="105" r="10.5" stroke="#fffcf1" fill={coral} strokeWidth="3.2" />
          </g>
        )}
        {pose === 'reply' && (
          <g className="pet-reply-card">
            <path
              fill="#e1f6eb"
              d="M68 101H118Q138 101 138 120V132Q138 147 121 147H84L67 158L68 146Q50 144 50 129V119Q50 101 68 101Z"
            />
            {[0, 1, 2].map((i) => (
              <circle
                key={i}
                cx={78 + 16 * i}
                cy="125"
                r="4.7"
                className="pet-reply-dot"
                fill={teal}
                stroke="none"
              />
            ))}
          </g>
        )}
        {pose === 'remind' && (
          <g className="pet-clock">
            <path d="M71 145L63 158M113 145L121 158" strokeWidth="6" fill="none" />
            <path
              d="M75 105Q65 89 54 99Q46 107 58 118Z M109 105Q119 89 130 99Q138 107 126 118Z"
              fill={coral}
            />
            <circle cx="92" cy="128" r="31.5" fill="#f4a261" />
            <circle cx="92" cy="128" r="24" fill="#fff8e5" strokeWidth="3" />
            <path d="M92 114V128L104 134" strokeWidth="5" fill="none" />
          </g>
        )}
        {(pose === 'pause' || pose === 'coffee') && (
          <g>
            <path d="M122 124Q147 118 144 133Q141 146 123 144" fill="none" strokeWidth="8" />
            <path
              d="M61 113Q91 118 126 113L122 144Q120 158 94 158Q66 157 65 144Z"
              fill={pose === 'coffee' ? '#df8a67' : '#a6cde0'}
            />
            <ellipse cx="93.5" cy="113" rx="32.5" ry="6" fill="#bd895b" />
            <g transform="translate(94 137) scale(1.34)" color="#fff9ed">
              <PawMark />
            </g>
            <path
              className="pet-steam"
              d="M79 104Q84 99 79 94M94 104Q99 99 94 94"
              fill="none"
              stroke="#a27c5f"
              strokeWidth="2.7"
            />
          </g>
        )}
        <g
          transform={
            pose === 'pause' || pose === 'coffee' || pose === 'remind'
              ? 'translate(19 5) scale(.80 .99)'
              : undefined
          }
        >
          <path d="M51 118C36 114 31 130 39 140Q46 148 57 143C68 138 65 121 51 118Z M137 118C150 114 159 128 151 138Q144 148 131 143C119 138 123 120 137 118Z" />
          <path
            d="M61 129L56 128M61 136L56 135M126 129L131 128M126 136L131 135"
            strokeWidth="2.5"
          />
        </g>
      </g>
    )
  return null
}

function ActionCues({ pose }: { pose: PetPose }) {
  if (pose === 'reply')
    return (
      <g className="pet-question-mark" strokeWidth="5.3" stroke={teal} fill="none">
        <path d="M161 26C162 12 181 14 180 26C180 32 169 34 169 40" />
        <circle cx="169" cy="48" r="3.1" fill={teal} stroke="none" />
      </g>
    )
  if (pose === 'message' || pose === 'remind' || pose === 'listen')
    return (
      <g
        className="pet-ear-lines"
        fill="none"
        stroke={pose === 'remind' ? coral : teal}
        strokeWidth="4.3"
      >
        {pose === 'listen' ? (
          <path d="M161 23Q171 30 166 41M169 14Q186 25 178 45" />
        ) : (
          <path d="M158 18L163 9M166 26L178 21M171 36L182 37" />
        )}
      </g>
    )
  if (pose === 'done')
    return (
      <g className="pet-seal" strokeWidth="4">
        <circle cx="91" cy="126" r="18" fill={teal} stroke="#fff8eb" />
        <path d="M83 126L89 132L100 119" fill="none" stroke="#fff" strokeWidth="4.7" />
      </g>
    )
  if (pose === 'land')
    return (
      <g className="pet-puff" stroke="#da9c43" strokeWidth="4" fill="none">
        <path d="M21 156L33 161M18 169H30M164 164L177 158M168 173H181" />
      </g>
    )
  return null
}

function Signals({ pose }: { pose: PetPose }) {
  if (pose === 'think')
    return (
      <g fill="#fffaf1" strokeWidth="2.7">
        <circle className="pet-dot-one" cx="173" cy="54" r="3.5" />
        <circle className="pet-dot-two" cx="179" cy="39" r="5.6" />
        <circle className="pet-dot-three" cx="174" cy="19" r="9.3" />
      </g>
    )
  if (pose === 'wait' || pose === 'error')
    return (
      <g className="pet-prompt">
        <circle
          cx="167"
          cy="39"
          r="16"
          fill={pose === 'wait' ? teal : coral}
          stroke="#fffaf0"
          strokeWidth="3"
        />
        <path
          d={pose === 'wait' ? 'M162 34Q163 28 169 30Q177 34 169 39L167 41' : 'M167 31V41'}
          fill="none"
          stroke="#fff"
          strokeWidth="3.8"
        />
        <circle cx="167" cy="47" r="2.3" fill="#fff" stroke="none" />
      </g>
    )
  if (pose === 'sleep')
    return (
      <g className="pet-zzz" strokeWidth="4" stroke="#5aa9a6" fill="none">
        <path d="M162 63H172L162 73H172M169 44H182L169 57H183M173 20H189L173 36H190" />
      </g>
    )
  if (pose === 'done')
    return (
      <>
        <Spark x={20} y={68} size={18} color="#ffb52f" />
        <Spark x={176} y={61} size={18} color="#ef8369" />
        <Spark x={39} y={27} size={12} color="#ffb52f" />
        <Spark x={172} y={28} size={9} color="#ffd35e" />
      </>
    )
  return null
}

export function DogArt({ pose = 'idle' }: { pose?: PetPose }) {
  const id = useId()
  const low = pose === 'lie' || pose === 'stretch' || pose === 'peek'
  const stepping = pose === 'walk' || pose === 'drag'
  const bib = 'url(#' + id + '-cream) ' + cream
  return (
    <svg
      className="pet-dog-art"
      data-pose={pose}
      viewBox="0 0 196 190"
      aria-hidden="true"
      fill={'url(#' + id + '-coat) ' + coat}
      stroke={'url(#' + id + '-ink) ' + ink}
      strokeWidth="5.3"
      strokeLinecap="round"
      strokeLinejoin="round"
    >
      <Pencil id={id} />
      <ellipse
        className="pet-dog-shadow"
        cx="98"
        cy="177"
        rx="59"
        ry="6"
        fill="#59331e"
        stroke="none"
        opacity=".14"
      />
      <g className="pet-dog-body">
        {low ? (
          <LowPose pose={pose} bib={bib} />
        ) : (
          <>
            <g className="pet-tail">
              <path d="M147 132C161 117 176 121 177 135C179 149 163 154 147 145Z" />
              <path d="M157 138Q163 139 165 134" strokeWidth="4.3" fill="none" />
            </g>
            {(pose === 'drag' || pose === 'done') && <RaisedPaws />}
            {stepping && <MovingFeet />}
            <g className="pet-torso">
              <path
                d={
                  stepping
                    ? 'M71 84C54 91 41 106 41 126C41 151 62 164 98 165C153 165 182 126 143 89Z'
                    : pose === 'done'
                      ? 'M71 84C54 91 41 106 41 126Q41 133 44 139C20 133 32 167 49 162L63 158Q95 175 131 161C142 177 166 172 153 149C168 127 160 103 143 89Z'
                      : pose === 'sleep' || pose === 'scratch'
                        ? 'M71 84C49 92 38 115 40 135C43 161 73 173 99 172C130 172 160 157 161 132Q162 106 143 89Z'
                        : 'M71 84C54 91 41 106 41 126C41 143 48 153 63 161C52 170 61 177 73 177Q91 177 88 166Q99 167 108 165C104 180 138 180 139 171Q140 166 136 162C165 148 170 112 143 89Z'
                }
              />
              <path
                fill={bib}
                stroke="none"
                d="M80 82C63 94 44 104 44 127
            C44 150 66 163 94 163C124 163 140 145 134 131
            C131 124 125 122 120 116Q115 104 111 85Z"
              />
              {pose === 'sleep' || pose === 'scratch' ? (
                <g>
                  <path d="M68 158C64 141 45 138 39 149C33 161 45 178 58 177Q66 177 73 168" />
                  <path d="M111 158C117 140 136 139 141 151C147 163 134 178 121 177Q113 176 107 170" />
                </g>
              ) : (
                pose !== 'done' && <path d="M81 164Q99 168 113 164" fill="none" strokeWidth="4.4" />
              )}
            </g>
            <LeftPaw pose={pose} />
            <Face pose={pose} bib={bib} />
            <Forepaws pose={pose} />
            <SignalProp pose={pose} />
            <DesktopProp pose={pose} />
            <ActionCues pose={pose} />
          </>
        )}
      </g>
      <Signals pose={pose} />
    </svg>
  )
}
