# Experiment C14, step 2 - have PowerPoint edit one cell of each table, and save what it made of it.
#
#   powershell -File tools/ground-truth/model/tables/edits/author.ps1 -Dir <work-dir> [-Deck <name>]
#
# Reads `<name>.pptx` and `edits-inputs.json`, writes `<name>-before.pptx`, `<name>-after.pptx` and the
# same pair from a second reading of the deck, `<name>-before-2.pptx` and `<name>-after-2.pptx`. A deck
# named with -NoEdit is only opened and saved, which is how PowerPoint is asked about ours.
param(
    [Parameter(Mandatory = $true)][string]$Dir,
    [string]$Deck = 'edits',
    [switch]$NoEdit
)

$ErrorActionPreference = 'Stop'
$msoTrue = -1
$msoFalse = 0
$ppSaveAsOpenXMLPresentation = 24

$root = (Resolve-Path -LiteralPath $Dir).Path
$inputs = (Get-Content -LiteralPath (Join-Path $root 'edits-inputs.json') -Raw -Encoding UTF8) | ConvertFrom-Json

$created = $false
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
catch { $app = New-Object -ComObject PowerPoint.Application; $created = $true }
if ($app.Presentations.Count -gt 0) { throw "PowerPoint has $($app.Presentations.Count) presentation(s) open; close them first" }
$app.DisplayAlerts = 1
$app.AutomationSecurity = 3

# `RRGGBB` as the object model takes it, blue in the high byte.
function Get-Rgb([string]$hex) {
    $n = [Convert]::ToInt32($hex, 16)
    return (($n -band 0xFF) -shl 16) -bor ($n -band 0xFF00) -bor (($n -shr 16) -band 0xFF)
}

# Characters are counted from zero with a field as one; PowerPoint counts from one, and a field as
# long as what it shows, which only the probes that begin with one have to allow for.
function Set-Typed($range, $edit, [int]$field) {
    $text = ([string]$edit.text).Replace("`n", "`r")
    $from = [int]$edit.from; if ($from -gt 0) { $from += $field }
    $length = if ($null -eq $edit.to) { $range.Length - $from } else { [int]$edit.to - [int]$edit.from }
    if ($length -gt 0) {
        if ($text -eq '') { $range.Characters($from + 1, $length).Delete() }
        else { $range.Characters($from + 1, $length).Text = $text }
        return
    }
    # A caret types in the look of the character before it, or of the one after at a paragraph's start.
    $start = $from -eq 0 -or $range.Text[$from - 1] -eq "`r"
    if (-not $start) { $range.Characters($from, 1).InsertAfter($text) | Out-Null; return }
    $after = if ($from -lt $range.Length -and $range.Text[$from] -ne "`r") { 1 } else { 0 }
    $range.Characters($from + 1, $after).InsertBefore($text) | Out-Null
}

function Edit-Cell($table, $edit) {
    $shape = $table.Cell($edit.row + 1, $edit.col + 1).Shape
    switch ($edit.kind) {
        'type' {
            $range = $shape.TextFrame.TextRange
            $field = if ($range.Text -match '^\d+') { $Matches[0].Length - 1 } else { 0 }
            Set-Typed $range $edit $field
        }
        'fill' {
            # A gradient or a pattern stays one until it is made solid, as the Shading menu does.
            if ($shape.Fill.Type -ne 1) { $shape.Fill.Solid() }
            $shape.Fill.ForeColor.RGB = Get-Rgb $edit.hex
        }
        'colour' { $shape.TextFrame.TextRange.Font.Color.RGB = Get-Rgb $edit.hex }
        default { throw "no such edit: $($edit.kind)" }
    }
}

try {
    foreach ($pass in @('', '-2')) {
        $pres = $app.Presentations.Open2007((Join-Path $root "$Deck.pptx"), $msoTrue, $msoFalse, $msoFalse, $msoFalse)
        try {
            $pres.SaveCopyAs((Join-Path $root "$Deck-before$pass.pptx"), $ppSaveAsOpenXMLPresentation)
            if (-not $NoEdit) {
                for ($k = 1; $k -le $pres.Slides.Count; $k++) {
                    $edit = $inputs[$k - 1]
                    try { Edit-Cell $pres.Slides.Item($k).Shapes.Item(1).Table $edit }
                    catch { throw "$($edit.id): $($_.Exception.Message)" }
                }
                $pres.SaveCopyAs((Join-Path $root "$Deck-after$pass.pptx"), $ppSaveAsOpenXMLPresentation)
            }
        }
        finally { $pres.Saved = $msoTrue; $pres.Close() }
    }
    $session = [ordered]@{ version = [string]$app.Version; build = [string]$app.Build }
    [IO.File]::WriteAllText((Join-Path $root "$Deck-session.json"), ($session | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
}
finally { if ($created) { $app.Quit() } }
Write-Host "$Deck saved twice"
