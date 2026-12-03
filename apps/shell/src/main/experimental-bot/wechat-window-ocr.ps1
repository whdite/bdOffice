# Loaded in the scoped WeChat reader. Only validated title, Send button and
# chat bubble rectangles reach Windows.Media.Ocr. Bitmaps live in memory.
$script:wxPixelCache = @{}
function Initialize-ChatOcr {
    if ($script:wxOcrReady) { return }
    if (!$script:wxNativeLoaded) {
        Add-Type -AssemblyName System.Drawing
        Add-Type -ReferencedAssemblies System.Drawing.dll -TypeDefinition $script:wxCaptureSource
        Add-Type -ReferencedAssemblies System.Drawing.dll -TypeDefinition $script:wxLayoutSource
        $script:wxNativeLoaded = $true
    }
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $script:wxDecoder = [Windows.Graphics.Imaging.BitmapDecoder,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
    $script:wxBitmap = [Windows.Graphics.Imaging.SoftwareBitmap,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
    $script:wxResult = [Windows.Media.Ocr.OcrResult,Windows.Foundation,ContentType=WindowsRuntime]
    $ocrType = [Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
    $script:wxEngine = $ocrType::TryCreateFromUserProfileLanguages()
    if (!$script:wxEngine) { throw 'wechat_ocr_unavailable' }
    $script:wxMaxImage = $ocrType::MaxImageDimension
    $script:wxAwait = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetGenericArguments().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
    } | Select-Object -First 1
    $script:wxOcrReady = $true
}
function Complete-ChatOcr($operation, [Type]$resultType) {
    $task = $script:wxAwait.MakeGenericMethod($resultType).Invoke($null, @($operation))
    return $task.GetAwaiter().GetResult()
}
function Read-ChatRectangle($image, $rect, $factor=2, $pad=6) {
    $factor=[Math]::Min([double]$factor,($script:wxMaxImage-2*$pad)/[Math]::Max($rect.Width,$rect.Height))
    $png = [WechatChatPixels]::OcrCrop($image, $rect, $factor, $pad)
    $memory = [IO.MemoryStream]::new($png, $false)
    $stream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($memory)
    try {
        $decoder = Complete-ChatOcr ($script:wxDecoder::CreateAsync($stream)) $script:wxDecoder
        $bitmap = Complete-ChatOcr ($decoder.GetSoftwareBitmapAsync()) $script:wxBitmap
        try {
            $result = Complete-ChatOcr ($script:wxEngine.RecognizeAsync($bitmap)) $script:wxResult
            $lines = foreach ($line in $result.Lines) {
                $buf = [Text.StringBuilder]::new()
                $prior = $null
                foreach ($word in $line.Words) {
                    $box = $word.BoundingRect
                    if ($prior -and $box.X - ($prior.X + $prior.Width) -gt [Math]::Max(2, $box.Height * .22)) {
                        [void]$buf.Append(' ')
                    }
                    [void]$buf.Append($word.Text)
                    $prior = $box
                }
                $buf.ToString()
            }
            return (($lines -join ([char]10)).Trim() -replace '(?<=[\u3400-\u9fff]) +(?=[\u3400-\u9fff])','')
        } finally { $bitmap.Dispose() }
    } finally { $stream.Dispose(); $memory.Dispose() }
}
function Get-RenderedChat($handle, $owner, $surface, $request) {
    Initialize-ChatOcr
    $image = [WechatWindowImage]::Capture([IntPtr]$handle, $owner)
    if (!$image) { return }
    try {
        $scale=[WechatWindowImage]::Scale([IntPtr]$handle)
        $pixels = [WechatChatPixels]::new($image, $scale)
        $prior = $script:wxPixelCache[$surface]
        if ($prior -and $prior.frame -and $prior.width -eq $image.Width -and $prior.height -eq $image.Height -and
            $prior.scale -eq $scale -and $prior.stamp -ceq $pixels.ViewStamp($prior.layout)) {
            $prior.at=[DateTime]::UtcNow
            if (!$request.conversation -or $request.conversation -ceq $prior.title) { return $prior.frame }
            return @{surface=$surface;conversation=$prior.title;method='ocr';rows=@()}
        }
        $layout = $pixels.Inspect()
        if (!$layout) { $script:wxPixelCache.Remove($surface); return }
        if ($prior -and $prior.header -eq $layout.HeaderPixels) {
            $title = $prior.title
        } else {
            if (![WechatChatPixels]::IsSendButton($image,$layout.Send)) {
                $script:wxPixelCache.Remove($surface)
                return
            }
            $title = (Read-ChatRectangle $image $layout.Title 1.5 36).Trim()
        }
        if (!$title -or $title.Length -gt 180 -or $title.Contains([char]10)) { return }
        $cache = @{ title=$title; header=$layout.HeaderPixels; rows=@{}; at=[DateTime]::UtcNow }
        $batch = [Collections.Generic.List[object]]::new()
        if (!$request.conversation -or $title -ceq $request.conversation) {
            foreach ($bubble in @($layout.Bubbles | Select-Object -Last 20)) {
                $key = $bubble.Pixels
                if ($prior -and $prior.title -ceq $title -and $prior.rows.ContainsKey($key)) {
                    $value = $prior.rows[$key]
                } else {
                    $value = Read-ChatRectangle $image $bubble.Bounds
                }
                if($value.Length -gt 801){$value=$value.Substring(0,801)}
                $cache.rows[$key] = $value
                if (!$value) { continue }
                $batch.Add(@{ text=$value.Substring(0,[Math]::Min(800,$value.Length)); truncated=($value.Length -gt 800);
                    kind='text'; side=$(if ($bubble.Outgoing) { 'right' } else { 'left' }) })
            }
        }
        $frame=@{ surface=$surface; conversation=$title; method='ocr'; rows=$batch.ToArray() }
        if(!$request.conversation -or $title -ceq $request.conversation) {
            $cache.frame=$frame;$cache.layout=$layout;$cache.width=$image.Width;$cache.height=$image.Height
            $cache.scale=$scale;$cache.stamp=$pixels.ViewStamp($layout)
        }
        $script:wxPixelCache[$surface]=$cache
        return $frame
    } finally { $image.Dispose() }
}
