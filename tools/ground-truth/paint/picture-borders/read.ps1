# Experiment C15, step 2 - export what PowerPoint draws of each slide, twice.
#
#   powershell -File tools/ground-truth/paint/picture-borders/read.ps1 -Dir <work-dir>
#
# An EMF holds every border as the outline its pen goes along. The second pass is the control:
# `analyse.ts` throws unless both drew the same.
param([Parameter(Mandatory = $true)][string]$Dir)

$ErrorActionPreference = 'Stop'
$msoTrue = -1
$msoFalse = 0

$root = (Resolve-Path -LiteralPath $Dir).Path
$file = Join-Path $root 'picture-borders.pptx'

$created = $false
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
catch { $app = New-Object -ComObject PowerPoint.Application; $created = $true }
if ($app.Presentations.Count -gt 0) { throw "PowerPoint has $($app.Presentations.Count) presentation(s) open; close them first" }
$app.DisplayAlerts = 1
$app.AutomationSecurity = 3
$session = [ordered]@{ version = [string]$app.Version; build = [string]$app.Build; at = (Get-Date).ToUniversalTime().ToString('o') }

foreach ($pass in @('first', 'again')) {
    New-Item -ItemType Directory -Force -Path (Join-Path $root $pass) | Out-Null
    # Opened without repair, so a file PowerPoint has to mend is a failure here.
    $pres = $app.Presentations.Open2007($file, $msoTrue, $msoFalse, $msoFalse, $msoFalse)
    try {
        for ($k = 1; $k -le $pres.Slides.Count; $k++) {
            $pres.Slides.Item($k).Export((Join-Path $root ('{0}/{1:D2}.emf' -f $pass, ($k - 1))), 'EMF', 1920, 1080)
        }
        $session['slides'] = $pres.Slides.Count
    }
    finally { $pres.Saved = $msoTrue; $pres.Close() }
}

[IO.File]::WriteAllText((Join-Path $root 'session.json'), ($session | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
if ($created) { try { $app.Quit() } catch {} }
try { [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {}
Write-Host "$($session.slides) slides, twice"
