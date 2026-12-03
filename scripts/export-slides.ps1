# Exports every slide of a deck to PNG through the installed Microsoft PowerPoint.
#
# Output: one JSON object per line on stdout (UTF-8, no BOM):
#   {"type":"info","count":N,"width":W,"height":H}
#   {"type":"slide","index":i,"file":"slideI.png","hidden":bool,"notes":"..."}
#   {"type":"cancelled"}                       (cancel.flag found in -Out)
#   {"type":"error","code":"...","message":"..."}   (exit code 1)
#
# Never quits a PowerPoint that was already running. Never touches presentations
# it did not open. Pure ASCII on purpose: Windows PowerShell 5.1 reads a
# BOM-less script as ANSI.
param(
  [Parameter(Mandatory = $true)][string]$In,
  [Parameter(Mandatory = $true)][string]$Out,
  [int]$Width = 1920
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false

# PowerPoint's "class not registered" HRESULT (0x80040154) means Office is missing.
$HR_CLASS_NOT_REGISTERED = -2147221005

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

# A deck left open by an earlier run that was killed (timeout) before its Close. Only
# the extension's own temp copies qualify: the folder must be named sve-pptx, the file
# deck-<12 hex>.pptx|pptm, and its out-<id> folder must already be gone (the extension
# removes the deck and then the out folder when a run ends). Another window's export
# still has its out folder, so it is never touched. The user's presentations are never
# matched.
function Close-Orphans($app) {
  $count = [int]$app.Presentations.Count
  for ($k = $count; $k -ge 1; $k--) {
    $p = $null
    try {
      $p = $app.Presentations.Item($k)
      $full = [string]$p.FullName
      $leaf = Split-Path -Leaf $full
      $dir = Split-Path -Parent $full
      if ((Split-Path -Leaf $dir) -eq 'sve-pptx' -and $leaf -match '^deck-([0-9a-f]{12})\.(pptx|pptm)$') {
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

$exitCode = 0
$stage = ''
$app = $null
$pres = $null
$oldAlerts = $null
$wasRunning = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0

try {
  try {
    $app = New-Object -ComObject PowerPoint.Application
  } catch {
    if ($_.Exception.HResult -eq $HR_CLASS_NOT_REGISTERED) {
      Emit ([ordered]@{ type = 'error'; code = 'not-installed'; message = 'Microsoft PowerPoint is not installed.' })
      $exitCode = 1
      throw 'handled'
    }
    throw
  }

  if (-not (Test-Path -LiteralPath $Out)) {
    New-Item -ItemType Directory -Path $Out -Force | Out-Null
  }

  try { Close-Orphans $app } catch { }

  $oldAlerts = $app.DisplayAlerts
  $app.DisplayAlerts = 1   # ppAlertsNone
  # ReadOnly, not Untitled, no window: the deck never gets a window or a save prompt.
  $stage = 'open'
  $pres = $app.Presentations.Open($In, -1, 0, 0)
  $stage = 'read'

  $count = [int]$pres.Slides.Count
  $slideWidth = [double]$pres.PageSetup.SlideWidth
  $slideHeight = [double]$pres.PageSetup.SlideHeight
  if ($slideWidth -le 0 -or $slideHeight -le 0) { throw 'The deck has an invalid page size.' }
  $height = [int][Math]::Round($Width * $slideHeight / $slideWidth)

  Emit ([ordered]@{ type = 'info'; count = $count; width = $Width; height = $height })

  for ($i = 1; $i -le $count; $i++) {
    if (Test-Path -LiteralPath (Join-Path $Out 'cancel.flag')) {
      Emit ([ordered]@{ type = 'cancelled' })
      break
    }
    $slide = $pres.Slides.Item($i)
    $file = "slide$i.png"
    $slide.Export((Join-Path $Out $file), 'PNG', $Width, $height)
    $hidden = ($slide.SlideShowTransition.Hidden -eq -1)   # msoTrue
    $notes = Get-NotesText $slide
    Emit ([ordered]@{ type = 'slide'; index = $i; file = $file; hidden = $hidden; notes = $notes })
    Release $slide
  }
} catch {
  if ($_.Exception.Message -ne 'handled') {
    $code = ''
    if ($_.Exception.HResult -eq $HR_CLASS_NOT_REGISTERED) { $code = 'not-installed' }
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
    $remaining = -1
    try { $remaining = [int]$app.Presentations.Count } catch { }
    # Quit only an instance this script started, and only when nothing is open in it.
    if (-not $wasRunning -and $remaining -eq 0) {
      try { $app.Quit() } catch { }
    }
    Release $app
    $app = $null
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

exit $exitCode
