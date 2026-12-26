# Experiment C10, step 2 - ask PowerPoint how large each table is and export what it draws.
#
#   powershell -File tools/ground-truth/render/tables/layout/read.ps1 -Dir <work-dir> [-Decks <id>,<id>]
#
# Each slide is exported as an EMF, which holds every fill and text run with its position, and each
# table's column widths and row heights come from the object model. The control deck is read first
# and last in every session; `-Decks` reads only the named ones between.
param(
    [Parameter(Mandatory = $true)][string]$Dir,
    [string]$Decks = ''
)

$ErrorActionPreference = 'Stop'
$msoTrue = -1
$msoFalse = 0
$msoGroup = 6

$root = (Resolve-Path -LiteralPath $Dir).Path
$inputs = (Get-Content -LiteralPath (Join-Path $root 'layout-inputs.json') -Raw -Encoding UTF8) | ConvertFrom-Json
foreach ($sub in @('readings', 'emf')) { New-Item -ItemType Directory -Force -Path (Join-Path $root $sub) | Out-Null }

$ids = @($Decks -split ',' | Where-Object { $_ -ne '' })
$missing = @($ids | Where-Object { @($inputs.decks.id) -notcontains $_ })
if ($missing.Count -gt 0) { throw "no such deck in layout-inputs.json: $($missing -join ', ')" }
$control = @($inputs.decks | Where-Object { $_.id -eq 'control' })[0]
$between = @($inputs.decks | Where-Object { $_.id -ne 'control' -and ($ids.Count -eq 0 -or $ids -contains $_.id) })

$created = $false
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
catch { $app = New-Object -ComObject PowerPoint.Application; $created = $true }
if ($app.Presentations.Count -gt 0) { throw "PowerPoint has $($app.Presentations.Count) presentation(s) open; close them first" }
$app.DisplayAlerts = 1
$app.AutomationSecurity = 3
$session = [ordered]@{ version = [string]$app.Version; build = [string]$app.Build; at = (Get-Date).ToUniversalTime().ToString('o') }

function Find-Table($shape) {
    if ($shape.Type -ne $msoGroup) { return $shape }
    foreach ($item in $shape.GroupItems) { if ($item.HasTable) { return $item } }
    throw "no table in group $($shape.Name)"
}

$clock = [Diagnostics.Stopwatch]::StartNew()
function Read-Deck($deck, [string]$name) {
    $record = [ordered]@{ id = $name; deck = $deck.id; opened = $false; repaired = $null; error = $null; session = $session; slides = @() }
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
                $slide = $pres.Slides.Item($k)
                $emf = 'emf/{0}-{1:D2}.emf' -f $name, ($k - 1)
                $slide.Export((Join-Path $root $emf), 'EMF', 1920, 1080)
                $table = (Find-Table $slide.Shapes.Item(1)).Table
                $record.slides += , ([ordered]@{
                    probe = $deck.slides[$k - 1]
                    cols = @(1..$table.Columns.Count | ForEach-Object { [double]$table.Columns.Item($_).Width })
                    rows = @(1..$table.Rows.Count | ForEach-Object { [double]$table.Rows.Item($_).Height })
                    emf = $emf
                })
            }
        }
        finally { try { $pres.Saved = $msoTrue; $pres.Close() } catch {} }
    }
    $json = $record | ConvertTo-Json -Depth 6
    [IO.File]::WriteAllText((Join-Path $root "readings/$name.json"), $json, (New-Object Text.UTF8Encoding($false)))
    $state = if (-not $record.opened) { 'REFUSED' } elseif ($record.repaired) { 'REPAIRED' } else { 'ok' }
    Write-Host ('{0,-14} {1,-9} {2,3} slides  {3:N0} s' -f $name, $state, $record.slides.Count, $clock.Elapsed.TotalSeconds)
}

Read-Deck $control 'control'
foreach ($deck in $between) { Read-Deck $deck $deck.id }
Read-Deck $control 'control-again'

if ($created) { try { $app.Quit() } catch {} }
try { [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {}
Write-Host 'done'
