# Read-only Windows accessibility and window-scoped OCR worker. The first
# line of the parent process protocol contains bundled source, never user text.
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
$desktop = [System.Windows.Automation.AutomationElement]::RootElement
$session = [Diagnostics.Process]::GetCurrentProcess().SessionId

function Get-ChatControls($root) {
    $queue = [Collections.Queue]::new()
    $queue.Enqueue(@($root, 0, $false))
    $header = $null
    $list = $null
    $visited = 0
    while ($queue.Count -and $visited -lt 420) {
        $entry = $queue.Dequeue()
        $element = $entry[0]
        $depth = $entry[1]
        $inMessages = $entry[2]
        $visited++
        $props = $element.Current
        $leafId = ([string]$props.AutomationId -split '\.')[-1]
        if ($leafId -in @('current_chat_name_label', 'chat_name_label','chat_title_label')) { $header = $element }
        if ($leafId -eq 'chat_message_list' -or ($inMessages -and $props.ControlType -eq [System.Windows.Automation.ControlType]::List)) { $list = $element }
        if ($header -and $list) { break }
        # Neighbouring chats, editors and unrelated documents are not part of the opened conversation.
        if ($leafId -in @('session_list','chat_message_list','chat_log_message_list') -or
            $props.IsPassword -or $depth -ge 16 -or
            $props.ControlType -in @([System.Windows.Automation.ControlType]::Edit, [System.Windows.Automation.ControlType]::Document, [System.Windows.Automation.ControlType]::ListItem)) { continue }
        $inside = $inMessages -or $props.ClassName -eq 'mmui::MessageView'
        $child = $walker.GetFirstChild($element)
        while ($child -and ($visited + $queue.Count) -lt 420) {
            $queue.Enqueue(@($child, ($depth + 1), $inside))
            $child = $walker.GetNextSibling($child)
        }
    }
    return @{ header=$header; list=$list }
}


function Get-AccessibleFrame($controls, $surface, $request) {
    $title=([string]$controls.header.Current.Name).Trim()
    if (!$title -or $title.Length -gt 300) { return }
    $rows=[Collections.Generic.List[object]]::new()
    if (!$request.conversation -or $request.conversation -ceq $title) {
        $row=$walker.GetLastChild($controls.list)
        $scanned=0
        while ($row -and $scanned -lt 80 -and $rows.Count -lt 20) {
            $scanned++
            $r=$row.Current
            if (!$r.IsOffscreen -and !$r.IsPassword -and $r.ClassName -in @('mmui::ChatTextItemView','mmui::ChatBubbleItemView','mmui::ChatFileItemView')) {
                $value=([string]$r.Name).Trim()
                if ($value) {
                    $rows.Insert(0, @{kind=$(if ($r.ClassName -eq 'mmui::ChatFileItemView') {'attachment'} else {'text'});
                        text=$value.Substring(0,[Math]::Min(800,$value.Length)); truncated=($value.Length -gt 800); side='unknown' })
                }
            }
            $row=$walker.GetPreviousSibling($row)
        }
    }
    if ($title -ceq ([string]$controls.header.Current.Name).Trim()) {
        $frame=@{surface=$surface; conversation=$title; method='uia'; rows=$rows.ToArray()}
        $scroll=$null
        if($controls.list.TryGetCurrentPattern([System.Windows.Automation.ScrollPattern]::Pattern,[ref]$scroll) -and $scroll.Current.VerticallyScrollable){
            $frame.atEnd=$scroll.Current.VerticalScrollPercent -ge 99
        }
        return $frame
    }
}
function Get-WechatSnapshot($request) {
    $windows=0;$logins=0;$chats=0;$processes=0;$rendered=0;$limited=$false
    $messages=[Collections.Generic.List[object]]::new()
    $frames=[Collections.Generic.List[object]]::new()
    $limit=[Math]::Min(20,[Math]::Max(1,[int]$request.limit))
    foreach ($key in @($script:wxPixelCache.Keys)) {
        if (([DateTime]::UtcNow-$script:wxPixelCache[$key].at).TotalSeconds -gt 30) { $script:wxPixelCache.Remove($key) }
    }
    foreach ($process in @(Get-Process -Name Weixin,WeChat -ErrorAction SilentlyContinue)) {
        if ($process.SessionId -ne $session -or ($request.onlyPid -and $process.Id -ne [int]$request.onlyPid)) { continue }
        $processes++
        try {
            $condition=[System.Windows.Automation.PropertyCondition]::new([System.Windows.Automation.AutomationElement]::ProcessIdProperty,[int]$process.Id)
            foreach ($root in $desktop.FindAll([System.Windows.Automation.TreeScope]::Children,$condition)) {
                try {
                    $props=$root.Current
                    if ($props.IsOffscreen) { continue }
                    $pattern=$null
                    if ($root.TryGetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern,[ref]$pattern) -and
                        $pattern.Current.WindowVisualState -eq [System.Windows.Automation.WindowVisualState]::Minimized) { continue }
                    $windows++
                    if ($props.ClassName -in @('mmui::LoginWindow','WeChatLoginWndForPC') -or $props.AutomationId -eq 'login_layout_') { $logins++;continue }
                    $handle=$props.NativeWindowHandle
                    $surface=('{0}-{1}-{2}' -f $process.Id,$process.StartTime.ToUniversalTime().Ticks,$handle)
                    $controls=Get-ChatControls $root
                    $frame=$null
                    if ($controls.header -and $controls.list -and !$controls.list.Current.IsOffscreen) {
                        $chats++
                        if ($request.read) { $frame=Get-AccessibleFrame $controls $surface $request }
                    } elseif ($props.ClassName -eq 'Qt51514QWindowIcon' -and $handle) {
                        $renderer=[System.Windows.Automation.PropertyCondition]::new([System.Windows.Automation.AutomationElement]::ClassNameProperty,'MMUIRenderSubWindowHW')
                        if ($root.FindFirst([System.Windows.Automation.TreeScope]::Descendants,$renderer)) {
                            $rendered++
                            if ($request.read -and $request.pixels) {
                                $frame=Get-RenderedChat $handle $process.Id $surface $request
                                if ($frame) { $chats++ }
                            }
                        }
                    }
                    if (!$frame) { continue }
                    if ($request.frames) { $frames.Add($frame); continue }
                    for ($i=$frame.rows.Count-1;$i -ge 0 -and $messages.Count -lt $limit;$i--) {
                        $row=$frame.rows[$i]
                        if(!$request.query -or $row.text.IndexOf([string]$request.query,[StringComparison]::OrdinalIgnoreCase) -ge 0){
                            $messages.Add(@{window=('window-'+$windows);conversation=$frame.conversation;method=$frame.method;
                                kind=$row.kind;text=$row.text;truncated=$row.truncated})
                        }
                    }
                } catch { $limited=$true }
            }
        } catch { $limited=$true }
    }
    $state=if ($chats) {'visible_chat'} elseif ($logins -and $logins -eq $windows -and !$limited) {'login_required'}
        elseif ($rendered) {'render_only'} elseif ($limited) {'unavailable'} elseif ($processes) {'no_visible_chat'} else {'not_running'}
    return @{state=$state;windows=$windows;loginWindows=$logins;readableWindows=$chats;messages=$messages.ToArray();frames=$frames.ToArray()}
}
while ($null -ne ($line=[Console]::In.ReadLine())) {
    try {
        $result=Get-WechatSnapshot (ConvertFrom-Json -InputObject $line)
        [Console]::WriteLine(($result|ConvertTo-Json -Depth 7 -Compress))
    } catch { [Console]::WriteLine('{"state":"unavailable","windows":0,"loginWindows":0,"readableWindows":0,"messages":[],"frames":[]}') }
}
