# Exports every slide of a deck to PNG through the installed Microsoft PowerPoint.
#
# Output: one JSON object per line on stdout (UTF-8, no BOM):
#   {"type":"info","count":N,"width":W,"height":H}
#   {"type":"thumb","index":i,"file":"thumbI.png"}   (small copy for the thumbnail strip)
#   {"type":"slide","index":i,"file":"slideI.png","hidden":bool,"notes":"..."}
# Each slide's thumb line comes right before its slide line; both files exist by then.
#   {"type":"locked"}                          (the export lock is held; sent first)
#   {"type":"cancelled"}                       (cancel.flag found in -Out)
#   {"type":"error","code":"...","message":"..."}   (exit code 1; code "busy": lock wait ran out)
#
# One export at a time on the machine: every run (and -Cleanup, -Sweep) holds the named
# mutex Local\sve-pptx-export from before it looks at PowerPoint until after it has
# restored PowerPoint's settings. Without it, two VS Code windows could each save the
# other's temporary settings as the "old" ones and leave them on the user's PowerPoint.
#
# -Cleanup runs after the extension had to kill an export (deadline): the killed
# script never reached its finally, so this closes that one deck, restores the
# settings it changed and quits PowerPoint only if that export started it.
#
# -Sweep -Work <folder> runs at the start of an extension host that found leftovers of a
# dead one: it handles the orphaned runs (see Close-Orphans) and never starts PowerPoint.
#
# Never quits a PowerPoint that was already running, or one that is visible or has
# a presentation open. Never touches presentations it did not open. Pure ASCII on
# purpose: Windows PowerShell 5.1 reads a BOM-less script as ANSI.
param(
  [string]$In = '',
  [string]$Out = '',
  [string]$Work = '',
  [int]$Width = 1920,
  [int]$ThumbWidth = 320,
  [int]$LockWaitMs = 100000,
  [switch]$Cleanup,
  [switch]$Sweep
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false

# "Class not registered" (0x80040154) and "invalid class string" (0x800401F3, an
# unregistered ProgID) both mean PowerPoint is not installed.
$HR_NOT_INSTALLED = @(-2147221164, -2147221005)
if ($Sweep) {
  if (-not $Work) { exit 2 }
  $WorkDir = $Work
  $StateFile = ''
} else {
  if (-not $In -or -not $Out) { exit 2 }
  $WorkDir = Split-Path -Parent $Out
  $StateFile = Join-Path $Out 'state.txt'
}
$LockName = 'Local\sve-pptx-export'
$script:Lock = $null
$script:LockHeld = $false
# Set when an orphaned run that had started PowerPoint left its deck open in this instance.
$script:InheritStarted = $false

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

# Take the machine-wide export lock, waiting at most $ms. Returns 'ok', 'timeout' or
# 'cancelled' (cancel.flag appeared while waiting). A holder that was killed leaves the
# mutex abandoned: the wait then succeeds with AbandonedMutexException, and that run's
# leftovers are the orphans Close-Orphans handles.
function Enter-Lock([int]$ms, [string]$cancelFlag) {
  $script:Lock = [System.Threading.Mutex]::new($false, $LockName)
  $deadline = [DateTime]::UtcNow.AddMilliseconds([Math]::Max(0, $ms))
  while ($true) {
    try {
      if ($script:Lock.WaitOne(250)) { $script:LockHeld = $true; return 'ok' }
    } catch {
      $e = $_.Exception
      while ($null -ne $e -and -not ($e -is [System.Threading.AbandonedMutexException])) { $e = $e.InnerException }
      if ($null -eq $e) { throw }
      $script:LockHeld = $true
      return 'ok'
    }
    if ($cancelFlag -and (Test-Path -LiteralPath $cancelFlag)) { return 'cancelled' }
    if ([DateTime]::UtcNow -ge $deadline) { return 'timeout' }
  }
}

function Exit-Lock {
  if ($script:LockHeld) {
    try { $script:Lock.ReleaseMutex() } catch { }
    $script:LockHeld = $false
  }
  if ($null -ne $script:Lock) {
    try { $script:Lock.Dispose() } catch { }
    $script:Lock = $null
  }
}

function Read-State([string]$file) {
  $state = @{}
  if ($file -and (Test-Path -LiteralPath $file)) {
    foreach ($line in Get-Content -LiteralPath $file -ErrorAction SilentlyContinue) {
      $kv = $line -split '=', 2
      if ($kv.Count -eq 2) { $state[$kv[0]] = $kv[1] }
    }
  }
  return $state
}

# True unless the PowerShell process that wrote this state is known to be gone. The start
# time guards against a reused process id.
function Test-RunAlive($state) {
  $id = 0
  if (-not [int]::TryParse([string]$state['pid'], [ref]$id)) { return $true }
  $p = $null
  try { $p = [System.Diagnostics.Process]::GetProcessById($id) } catch { return $false }
  $same = $true
  try { $same = ([string]$p.StartTime.ToUniversalTime().Ticks) -eq [string]$state['pidstart'] } catch { $same = $true }
  try { $p.Dispose() } catch { }
  return $same
}

# Close this instance's copy of deck-<id>, if it is open. Returns $true if it was.
function Close-Deck($app, [string]$id) {
  if ($null -eq $app) { return $false }
  $found = $false
  $count = [int]$app.Presentations.Count
  for ($k = $count; $k -ge 1; $k--) {
    $p = $null
    try {
      $p = $app.Presentations.Item($k)
      $full = [string]$p.FullName
      if ([string]::Equals((Split-Path -Parent $full), $WorkDir, [StringComparison]::OrdinalIgnoreCase) -and
          (Split-Path -Leaf $full) -match ('^deck-' + $id + '\.(pptx|pptm)$')) {
        $p.Close()
        $found = $true
      }
    } catch { }
    Release $p
  }
  return $found
}

# Leftovers of earlier runs, two kinds. Only the extension's own temp copies qualify: the
# file must sit directly in this script's work folder (compared exactly) and be named
# deck-<12 hex>.pptx|pptm. The user's presentations are never matched.
#
# 1. Orphaned runs: an out-<id> folder whose state file has no ended=1 and whose PowerShell
#    is gone. That run was killed (on WSL, killing the extension host ends PowerShell at its
#    next output line, before its finally), so its deck may still be open and PowerPoint's
#    settings may still be the temporary ones. Close the deck, restore the settings it saved,
#    then delete its files. Newest first, so the oldest run's saved values, the user's own,
#    are restored last. $app may be $null (PowerPoint not running): then only files go.
# 2. A deck whose out-<id> folder is already gone (the extension removes the deck and then
#    the out folder when a run ends). Another window's live export still has its out
#    folder and a live PowerShell, so it is never touched.
function Close-Orphans($app) {
  $mine = ''
  if ($Out) { $mine = Split-Path -Leaf $Out }
  $dirs = @(Get-ChildItem -LiteralPath $WorkDir -Directory -Force -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -match '^out-[0-9a-f]{12}$' -and $_.Name -ne $mine } |
    Sort-Object CreationTimeUtc -Descending)
  foreach ($d in $dirs) {
    try {
      $stateFile = Join-Path $d.FullName 'state.txt'
      $st = Read-State $stateFile
      if (-not $st.ContainsKey('pid') -or $st['ended'] -eq '1' -or (Test-RunAlive $st)) { continue }
      $id = $d.Name.Substring(4)
      $wasOpen = $false
      if ($null -ne $app) {
        try { $wasOpen = Close-Deck $app $id } catch { }
        if ($st.ContainsKey('alerts')) { try { $app.DisplayAlerts = [int]$st['alerts'] } catch { } }
        if ($st.ContainsKey('security')) { try { $app.AutomationSecurity = [int]$st['security'] } catch { } }
        if ($wasOpen -and $st['started'] -eq '1') { $script:InheritStarted = $true }
      }
      # Handled: never restore these values again, even if the files can't be deleted yet.
      try { Add-Content -LiteralPath $stateFile -Value 'ended=1' -Encoding Ascii } catch { }
      foreach ($ext in @('pptx', 'pptm')) {
        Remove-Item -LiteralPath (Join-Path $WorkDir ('deck-' + $id + '.' + $ext)) -Force -ErrorAction SilentlyContinue
      }
      Remove-Item -LiteralPath $d.FullName -Recurse -Force -ErrorAction SilentlyContinue
    } catch {
      # Leave it for the next run.
    }
  }

  if ($null -eq $app) { return }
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

# What this run is and what it changed, so -Cleanup or a later run can undo it after a kill.
$script:Run = [ordered]@{}
function Save-State {
  if (-not $StateFile) { return }
  $lines = @()
  foreach ($k in $script:Run.Keys) { $lines += ($k + '=' + $script:Run[$k]) }
  try { Set-Content -LiteralPath $StateFile -Value $lines -Encoding Ascii } catch { }
}

# Quit only an instance this script started, that nobody has opened a window in
# and that has no presentation open. A COM property read that fails comes back as
# $null rather than as an error, so a value that wasn't read never allows a Quit.
function Test-MayQuit($app, $started) {
  if (-not $started) { return $false }
  $presentations = $null
  try {
    $presentations = $app.Presentations
    if ($null -eq $presentations) { return $false }
    $count = $presentations.Count
    $visible = $app.Visible
  } catch {
    return $false
  } finally {
    Release $presentations
  }
  if ($null -eq $count -or $null -eq $visible) { return $false }
  if (-not ($count -is [int]) -or [int]$count -ne 0) { return $false }
  if ([int]$visible -eq -1) { return $false }   # msoTrue: the user is using it
  return $true
}

if ($Cleanup -or $Sweep) {
  $app = $null
  try {
    if ((Enter-Lock $LockWaitMs '') -ne 'ok') { exit 0 }
    # Never start PowerPoint here. Without it, its settings and open decks are gone
    # too: only the orphans' files are left to remove.
    $running = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
    if ($running) { $app = New-Object -ComObject PowerPoint.Application }
    if ($Sweep) {
      try { Close-Orphans $app } catch { }
      try { Remove-StaleItems } catch { }
      if ($null -ne $app -and (Test-MayQuit $app $script:InheritStarted)) { try { $app.Quit() } catch { } }
    } else {
      $state = Read-State $StateFile
      if ($null -ne $app) {
        $count = [int]$app.Presentations.Count
        for ($k = $count; $k -ge 1; $k--) {
          $p = $null
          try {
            $p = $app.Presentations.Item($k)
            if ([string]::Equals([string]$p.FullName, $In, [StringComparison]::OrdinalIgnoreCase)) { $p.Close() }
          } catch { }
          Release $p
        }
        # ended=1: the run (or a later run's orphan check) already restored them.
        if ($state['ended'] -ne '1') {
          if ($state.ContainsKey('alerts')) { try { $app.DisplayAlerts = [int]$state['alerts'] } catch { } }
          if ($state.ContainsKey('security')) { try { $app.AutomationSecurity = [int]$state['security'] } catch { } }
        }
        if (Test-MayQuit $app ($state['started'] -eq '1')) { try { $app.Quit() } catch { } }
      }
      if ($StateFile -and (Test-Path -LiteralPath $StateFile)) {
        try { Add-Content -LiteralPath $StateFile -Value 'ended=1' -Encoding Ascii } catch { }
      }
    }
  } catch {
  } finally {
    Release $app
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Exit-Lock
  }
  exit 0
}

$exitCode = 0
$stage = ''
$app = $null
$pres = $null
$oldAlerts = $null
$oldSecurity = $null
$started = $false

try {
  $got = Enter-Lock $LockWaitMs (Join-Path $Out 'cancel.flag')
  if ($got -eq 'cancelled') {
    Emit ([ordered]@{ type = 'cancelled' })
    throw 'handled'
  }
  if ($got -ne 'ok') {
    Emit ([ordered]@{ type = 'error'; code = 'busy'; message = 'PowerPoint is busy exporting a deck for another window.' })
    $exitCode = 1
    throw 'handled'
  }
  Emit ([ordered]@{ type = 'locked' })
  # Inside the lock: no other export can have started PowerPoint in the meantime.
  $started = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -eq 0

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
  $me = [System.Diagnostics.Process]::GetCurrentProcess()
  $script:Run['pid'] = [string]$me.Id
  try { $script:Run['pidstart'] = [string]$me.StartTime.ToUniversalTime().Ticks } catch { }
  $script:Run['started'] = [string][int][bool]$started
  Save-State

  # Orphans first: a killed run's saved settings are restored before this run reads them.
  try { Close-Orphans $app } catch { }
  if ($script:InheritStarted -and -not $started) {
    $started = $true
    $script:Run['started'] = '1'
  }
  try { Remove-StaleItems } catch { }

  $oldAlerts = $app.DisplayAlerts
  try { $oldSecurity = $app.AutomationSecurity } catch { $oldSecurity = $null }
  if ($null -ne $oldAlerts) { $script:Run['alerts'] = [string][int]$oldAlerts }
  if ($null -ne $oldSecurity) { $script:Run['security'] = [string][int]$oldSecurity }
  Save-State
  $app.DisplayAlerts = 1   # ppAlertsNone
  # msoAutomationSecurityForceDisable: macros in a .pptm never run and never prompt. Fail closed:
  # the deck is opened only once PowerPoint reports the setting back as 3. An old value that
  # could not be read counts as a failure too, since it could not be put back afterwards.
  $guarded = $false
  if ($null -ne $oldSecurity) {
    try {
      $app.AutomationSecurity = 3
      $guarded = ([int]$app.AutomationSecurity -eq 3)
    } catch { $guarded = $false }
  }
  if ($null -eq $oldSecurity -or -not $guarded) {
    Emit ([ordered]@{ type = 'error'; code = 'macro-guard'; message = 'PowerPoint could not be set to keep macros off, so the deck was not opened.' })
    $exitCode = 1
    throw 'handled'
  }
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
    if ($script:Run.Contains('pid')) {
      $script:Run['ended'] = '1'
      Save-State
    }
    if (Test-MayQuit $app $started) {
      try { $app.Quit() } catch { }
    }
    Release $app
    $app = $null
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
  Exit-Lock
}

exit $exitCode
