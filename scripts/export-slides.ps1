# Exports every slide of a deck to PNG through the installed Microsoft PowerPoint.
#
# Output: one JSON object per line on stdout (UTF-8, no BOM):
#   {"type":"info","count":N,"width":W,"height":H}
#   {"type":"thumb","index":i,"file":"thumbI.png"}   (small copy for the thumbnail strip)
#   {"type":"slide","index":i,"file":"slideI.png","hidden":bool,"notes":"..."}
# Each slide's thumb line comes right before its slide line; both files exist by then.
#   {"type":"cancelled"}                       (cancel.flag found in -Out)
#   {"type":"error","code":"...","message":"..."}   (exit code 1)
#
# -Cleanup runs after the extension had to kill an export (deadline): the killed
# script never reached its finally, so this closes that one deck, restores the
# settings it changed and quits PowerPoint only if that export started it.
#
# Never quits a PowerPoint that was already running, or one that is visible or has
# a presentation open. Never touches presentations it did not open. Pure ASCII on
# purpose: Windows PowerShell 5.1 reads a BOM-less script as ANSI.
param(
  [Parameter(Mandatory = $true)][string]$In,
  [Parameter(Mandatory = $true)][string]$Out,
  [int]$Width = 1920,
  [int]$ThumbWidth = 320,
  [switch]$Cleanup
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false

# "Class not registered" (0x80040154) and "invalid class string" (0x800401F3, an
# unregistered ProgID) both mean PowerPoint is not installed.
$HR_NOT_INSTALLED = @(-2147221164, -2147221005)
$WorkDir = Split-Path -Parent $Out
$StateFile = Join-Path $Out 'state.txt'

function Emit($obj) {
  $line = ConvertTo-Json -InputObject $obj -Compress
  [Console]::Out.WriteLine($line)
  [Console]::Out.Flush()
}

function Get-NotesText($slide) {
  try {
    $shapes = $slide.NotesPage.Item(1).Shapes
    for ($k = 1; $k -le $shapes.Count; $k++) {
      $shape = $shapes.Item($k)
      # msoPlaceholder = 14, ppPlaceholderBody = 2
      if ($shape.Type -eq 14 -and $shape.PlaceholderFormat.Type -eq 2 -and $shape.HasTextFrame -eq -1) {
        return ([string]$shape.TextFrame.TextRange.Text).Replace("`r", "`n")
      }
    }
  } catch {
    # Missing or unreadable notes count as empty notes.
  }
  return ''
}

function Release($obj) {
  if ($null -ne $obj) {
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch { }
  }
}

# A deck left open by an earlier run that was killed before its Close. Only the
# extension's own temp copies qualify: the file must sit directly in this script's
# work folder (the parent of -Out, compared exactly), be named deck-<12 hex>.pptx|pptm,
# and its out-<id> folder must already be gone (the extension removes the deck and
# then the out folder when a run ends). Another window's export still has its out
# folder, so it is never touched. The user's presentations are never matched.
function Close-Orphans($app) {
  $count = [int]$app.Presentations.Count
  for ($k = $count; $k -ge 1; $k--) {
    $p = $null
    try {
      $p = $app.Presentations.Item($k)
      $full = [string]$p.FullName
      $leaf = Split-Path -Leaf $full
      $dir = Split-Path -Parent $full
      if ([string]::Equals($dir, $WorkDir, [StringComparison]::OrdinalIgnoreCase) -and $leaf -match '^deck-([0-9a-f]{12})\.(pptx|pptm)$') {
        $outDir = Join-Path $dir ('out-' + $Matches[1])
        if (-not (Test-Path -LiteralPath $outDir)) {
          $p.Close()
          Remove-Item -LiteralPath $full -Force -ErrorAction SilentlyContinue
        }
      }
    } catch {
      # Not ours, or already gone: leave it alone.
    }
    Release $p
  }
}

# Temp decks and out folders older than a day: left behind when VS Code or this
# script was killed. Only names this script creates, only in its own work folder.
function Remove-StaleItems {
  if ((Split-Path -Leaf $WorkDir) -ne 'sve-pptx') { return }
  $cutoff = (Get-Date).AddDays(-1)
  Get-ChildItem -LiteralPath $WorkDir -Force -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -match '^(deck-[0-9a-f]{12}\.(pptx|pptm)|out-[0-9a-f]{12})$' -and $_.LastWriteTime -lt $cutoff } |
    ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction SilentlyContinue }
}

# What this run changed, so -Cleanup can undo it after a kill.
function Save-State($started, $alerts, $security) {
  $lines = @('started=' + [int][bool]$started)
  if ($null -ne $alerts) { $lines += ('alerts=' + [int]$alerts) }
  if ($null -ne $security) { $lines += ('security=' + [int]$security) }
  try { Set-Content -LiteralPath $StateFile -Value $lines -Encoding Ascii } catch { }
}

# Quit only an instance this script started, that nobody has opened a window in
# and that has no presentation open.
function Test-MayQuit($app, $started) {
  if (-not $started) { return $false }
  try {
    if ([int]$app.Presentations.Count -ne 0) { return $false }
    if ([int]$app.Visible -eq -1) { return $false }   # msoTrue: the user is using it
  } catch { return $false }
  return $true
}

if ($Cleanup) {
  $state = @{}
  if (Test-Path -LiteralPath $StateFile) {
    foreach ($line in Get-Content -LiteralPath $StateFile) {
      $kv = $line -split '=', 2
      if ($kv.Count -eq 2) { $state[$kv[0]] = $kv[1] }
    }
  }
  # Nothing to clean when PowerPoint is not running; never start it here.
  if (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -eq 0) { exit 0 }
  $app = $null
  try {
    $app = New-Object -ComObject PowerPoint.Application
    $count = [int]$app.Presentations.Count
    for ($k = $count; $k -ge 1; $k--) {
      $p = $null
      try {
        $p = $app.Presentations.Item($k)
        if ([string]::Equals([string]$p.FullName, $In, [StringComparison]::OrdinalIgnoreCase)) { $p.Close() }
      } catch { }
      Release $p
    }
    if ($state.ContainsKey('alerts')) { try { $app.DisplayAlerts = [int]$state['alerts'] } catch { } }
    if ($state.ContainsKey('security')) { try { $app.AutomationSecurity = [int]$state['security'] } catch { } }
    if (Test-MayQuit $app ($state['started'] -eq '1')) { try { $app.Quit() } catch { } }
  } catch {
  } finally {
    Release $app
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
  exit 0
}

$exitCode = 0
$stage = ''
$app = $null
$pres = $null
$oldAlerts = $null
$oldSecurity = $null
$wasRunning = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0

try {
  try {
    $app = New-Object -ComObject PowerPoint.Application
  } catch {
    if ($HR_NOT_INSTALLED -contains $_.Exception.HResult) {
      Emit ([ordered]@{ type = 'error'; code = 'not-installed'; message = 'Microsoft PowerPoint is not installed.' })
      $exitCode = 1
      throw 'handled'
    }
    throw
  }

  if (-not (Test-Path -LiteralPath $Out)) {
    New-Item -ItemType Directory -Path $Out -Force | Out-Null
  }
  Save-State (-not $wasRunning) $null $null

  try { Close-Orphans $app } catch { }
  try { Remove-StaleItems } catch { }

  $oldAlerts = $app.DisplayAlerts
  try { $oldSecurity = $app.AutomationSecurity } catch { $oldSecurity = $null }
  Save-State (-not $wasRunning) $oldAlerts $oldSecurity
  $app.DisplayAlerts = 1   # ppAlertsNone
  # msoAutomationSecurityForceDisable: macros in a .pptm never run and never prompt.
  if ($null -ne $oldSecurity) { try { $app.AutomationSecurity = 3 } catch { } }
  # ReadOnly, not Untitled, no window: the deck never gets a window or a save prompt.
  $stage = 'open'
  $pres = $app.Presentations.Open($In, -1, 0, 0)
  $stage = 'read'

  $count = [int]$pres.Slides.Count
  $slideWidth = [double]$pres.PageSetup.SlideWidth
  $slideHeight = [double]$pres.PageSetup.SlideHeight
  if ($slideWidth -le 0 -or $slideHeight -le 0) { throw 'The deck has an invalid page size.' }
  $height = [int][Math]::Round($Width * $slideHeight / $slideWidth)
  $thumbHeight = [int][Math]::Max(1, [Math]::Round($ThumbWidth * $slideHeight / $slideWidth))

  Emit ([ordered]@{ type = 'info'; count = $count; width = $Width; height = $height })

  for ($i = 1; $i -le $count; $i++) {
    if (Test-Path -LiteralPath (Join-Path $Out 'cancel.flag')) {
      Emit ([ordered]@{ type = 'cancelled' })
      break
    }
    $slide = $pres.Slides.Item($i)
    $file = "slide$i.png"
    $slide.Export((Join-Path $Out $file), 'PNG', $Width, $height)
    # Same COM session, same slide: the thumbnail strip never decodes full-size PNGs.
    $thumb = "thumb$i.png"
    $slide.Export((Join-Path $Out $thumb), 'PNG', $ThumbWidth, $thumbHeight)
    $hidden = ($slide.SlideShowTransition.Hidden -eq -1)   # msoTrue
    $notes = Get-NotesText $slide
    Emit ([ordered]@{ type = 'thumb'; index = $i; file = $thumb })
    Emit ([ordered]@{ type = 'slide'; index = $i; file = $file; hidden = $hidden; notes = $notes })
    Release $slide
  }
} catch {
  if ($_.Exception.Message -ne 'handled') {
    $code = ''
    if ($HR_NOT_INSTALLED -contains $_.Exception.HResult) { $code = 'not-installed' }
    elseif ($stage -eq 'open') { $code = 'open-failed' }
    Emit ([ordered]@{ type = 'error'; code = $code; message = [string]$_.Exception.Message })
    $exitCode = 1
  }
} finally {
  if ($null -ne $pres) {
    try { $pres.Close() } catch { }
    Release $pres
    $pres = $null
  }
  if ($null -ne $app) {
    try { if ($null -ne $oldAlerts) { $app.DisplayAlerts = $oldAlerts } } catch { }
    try { if ($null -ne $oldSecurity) { $app.AutomationSecurity = $oldSecurity } } catch { }
    if (Test-MayQuit $app (-not $wasRunning)) {
      try { $app.Quit() } catch { }
    }
    Release $app
    $app = $null
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

exit $exitCode
