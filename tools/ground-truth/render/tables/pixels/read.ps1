# Experiment C12, step 2 - export what PowerPoint draws of the tables, as pictures at five widths.
#
#   powershell -File tools/ground-truth/render/tables/pixels/read.ps1 -Dir <work-dir> [-Decks <id>,<id>]
#
# The first deck is read again at the end of every session; `-Decks` reads only the named ones.
param(
    [Parameter(Mandatory = $true)][string]$Dir,
    [string]$Decks = ''
)

$ErrorActionPreference = 'Stop'
$msoTrue = -1
$msoFalse = 0

$root = (Resolve-Path -LiteralPath $Dir).Path
$inputs = (Get-Content -LiteralPath (Join-Path $root 'pixels-inputs.json') -Raw -Encoding UTF8) | ConvertFrom-Json
foreach ($sub in @('readings', 'png')) { New-Item -ItemType Directory -Force -Path (Join-Path $root $sub) | Out-Null }

$ids = @($Decks -split ',' | Where-Object { $_ -ne '' })
$missing = @($ids | Where-Object { @($inputs.decks.id) -notcontains $_ })
if ($missing.Count -gt 0) { throw "no such deck in pixels-inputs.json: $($missing -join ', ')" }
$chosen = @($inputs.decks | Where-Object { $ids.Count -eq 0 -or $ids -contains $_.id })

$created = $false
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
catch { $app = New-Object -ComObject PowerPoint.Application; $created = $true }
if ($app.Presentations.Count -gt 0) { throw "PowerPoint has $($app.Presentations.Count) presentation(s) open; close them first" }
$app.DisplayAlerts = 1
$app.AutomationSecurity = 3
$session = [ordered]@{ version = [string]$app.Version; build = [string]$app.Build; at = (Get-Date).ToUniversalTime().ToString('o') }

$clock = [Diagnostics.Stopwatch]::StartNew()
function Read-Deck($deck, [string]$name) {
    $record = [ordered]@{ id = $name; deck = $deck.id; opened = $false; repaired = $null; error = $null; session = $session; pictures = @() }
    $file = Join-Path $root $deck.file
    $pres = $null
    try { $pres = $app.Presentations.Open2007($file, $msoTrue, $msoFalse, $msoFalse, $msoFalse); $record.opened = $true; $record.repaired = $false }
    catch {
        $record.error = $_.Exception.Message
        try { $pres = $app.Presentations.Open2007($file, $msoTrue, $msoFalse, $msoFalse, $msoTrue); $record.opened = $true; $record.repaired = $true }
        catch { $pres = $null }
    }
    if ($null -ne $pres) {
        try {
            for ($k = 1; $k -le $pres.Slides.Count; $k++) {
                foreach ($width in $inputs.widths) {
                    $png = 'png/{0}-{1}-{2}.png' -f $name, ($k - 1), $width
                    $pres.Slides.Item($k).Export((Join-Path $root $png), 'PNG', $width, [int]($width * 9 / 16))
                    $record.pictures += , ([ordered]@{ slide = $k - 1; width = $width; png = $png })
                }
            }
        }
        finally { try { $pres.Saved = $msoTrue; $pres.Close() } catch {} }
    }
    $json = $record | ConvertTo-Json -Depth 6
    [IO.File]::WriteAllText((Join-Path $root "readings/$name.json"), $json, (New-Object Text.UTF8Encoding($false)))
    $state = if (-not $record.opened) { 'REFUSED' } elseif ($record.repaired) { 'REPAIRED' } else { 'ok' }
    Write-Host ('{0,-14} {1,-9} {2,3} pictures  {3:N0} s' -f $name, $state, $record.pictures.Count, $clock.Elapsed.TotalSeconds)
}

foreach ($deck in $chosen) { Read-Deck $deck $deck.id }
Read-Deck $chosen[0] 'again'

if ($created) { try { $app.Quit() } catch {} }
try { [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {}
Write-Host 'done'
