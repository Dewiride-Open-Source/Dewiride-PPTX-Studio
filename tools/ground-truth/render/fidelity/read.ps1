# Experiment F1, step 1 - ask PowerPoint to draw the corpus.
#
#   powershell -File tools/ground-truth/render/fidelity/read.ps1 -Dir <work-dir>
#
# Draws each deck of `oracle-inputs.json` twice at every width it names, read-only and with repair
# refused. `Presentation.Export` draws what the screen shows; `Slide.Export` leaves out a file's own
# table styles and embedded fonts (ADR 0073).

param(
    [Parameter(Mandatory = $true)][string]$Dir
)

$ErrorActionPreference = 'Stop'

$msoTrue = -1
$msoFalse = 0
$ppAlertsNone = 1
$msoAutomationSecurityForceDisable = 3

$root = (Resolve-Path -LiteralPath $Dir).Path
$inputsPath = Join-Path $root 'oracle-inputs.json'
if (-not (Test-Path -LiteralPath $inputsPath)) {
    throw "no oracle-inputs.json in $root - run tools/ground-truth/render/fidelity/analyse.ts --capture first"
}
$inputs = (Get-Content -LiteralPath $inputsPath -Raw -Encoding UTF8) | ConvertFrom-Json

$started = $false
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
catch { $app = New-Object -ComObject PowerPoint.Application; $started = $true }
$app.DisplayAlerts = $ppAlertsNone
$app.AutomationSecurity = $msoAutomationSecurityForceDisable
# Read before the loop: every property of an application that has quit is null.
$powerpoint = '{0} build {1}' -f $app.Version, $app.Build

# Every slide as a PNG in a folder of its own. PowerPoint cuts a folder's name at its last dot.
function Export-Deck($pres, [string]$folder, [int]$width, [int]$height) {
    $path = Join-Path $root $folder
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Recurse -Force }
    $pres.Export($path, 'PNG', $width, $height)
}

$records = @()
try {
    foreach ($deck in $inputs.decks) {
        $record = [ordered]@{ id = $deck.id; path = $deck.path; slides = @(); error = $null }
        $pres = $null
        try {
            $full = Join-Path $inputs.repo $deck.path
            $pres = $app.Presentations.Open2007($full, $msoTrue, $msoFalse, $msoFalse, $msoFalse)
            $record.pointWidth = [double]$pres.PageSetup.SlideWidth
            $record.pointHeight = [double]$pres.PageSetup.SlideHeight
            foreach ($w in @($inputs.rasterWidth) + @($deck.zoomWidths)) {
                $width = [int]$w
                # Half up, as `geometryOf` rounds.
                $height = [int][Math]::Round($width * $record.pointHeight / $record.pointWidth, [MidpointRounding]::AwayFromZero)
                $first = '{0}-{1}' -f $deck.id, $width
                $again = $first + '-again'
                Export-Deck $pres $first $width $height
                Export-Deck $pres $again $width $height
                for ($i = 1; $i -le $pres.Slides.Count; $i++) {
                    $record.slides += [ordered]@{
                        slide = $i; width = $width; height = $height
                        file = "$first/Slide$i.PNG"; again = "$again/Slide$i.PNG"
                    }
                }
            }
        }
        catch { $record.error = $_.Exception.Message }
        finally { if ($null -ne $pres) { try { $pres.Close() } catch {} } }
        $records += $record
    }
}
finally {
    if ($started) { try { $app.Quit() } catch {} }
}

$out = [ordered]@{ rasterWidth = [int]$inputs.rasterWidth; powerpoint = $powerpoint; decks = $records }
[IO.File]::WriteAllText((Join-Path $root 'oracle-export.json'), ($out | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding($false)))
Write-Output ('exported {0} deck(s) to {1}' -f $records.Count, $root)
