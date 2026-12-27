# Opens the report in Power BI Desktop, loads the data, asks the model for its numbers and takes a picture of each page.
# Made for the GitHub workflow "Power BI Desktop". Everything it finds goes into the folder $Out.
param([string]$Out = "out")
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = (Resolve-Path $Out).Path
$bin = "$env:ProgramFiles\Microsoft Power BI Desktop\bin"
$env:PBI_DESKTOP_PATH = "$bin\PBIDesktop.exe"

function Screen($name) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
    $picture = New-Object System.Drawing.Bitmap $b.Width, $b.Height
    [System.Drawing.Graphics]::FromImage($picture).CopyFromScreen(0, 0, 0, 0, $picture.Size)
    $picture.Save("$Out\$name.png")
}

# The report reads its data from the web. Here it reads the files of this checkout, so that new data is tested before it is online.
$file = "$root\report\CO2 emissions.SemanticModel\definition\expressions.tmdl"
$text = [IO.File]::ReadAllText($file) -replace '"https://raw[^"]*"', "`"$root\data\`""
[IO.File]::WriteAllText($file, $text)

try {
    powerbi-desktop open "$root\report\CO2 emissions.pbip" --timeout 240 | Tee-Object "$Out\open.json"
    $model = $null
    foreach ($try in 1..30) {
        $status = powerbi-desktop status --wait-seconds 20 | Out-String
        $status | Set-Content "$Out\status.json"
        if ($status -match '"serverName":\s*"([^"]+)"') { $server = $Matches[1]; if ($status -match '"databaseName":\s*"([^"]+)"') { $model = $Matches[1]; break } }
        Start-Sleep 5
    }
    Screen "screen-opened"
    if (-not $model) { throw "Power BI Desktop did not load the model. See screen-opened.png and status.json." }
    $id = [regex]::Match($status, '"pid":\s*"?(\d+)').Groups[1].Value

    Add-Type -Path "$bin\Microsoft.PowerBI.AdomdClient.dll"
    $link = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection "Data Source=$server;Initial Catalog=$model"
    $link.Open()
    function Ask($query) {
        $command = $link.CreateCommand(); $command.CommandText = $query
        $reader = $command.ExecuteReader(); $rows = @()
        while ($reader.Read()) { $row = [ordered]@{}; foreach ($i in 0..($reader.FieldCount - 1)) { $row[$reader.GetName($i).Trim("[", "]")] = $reader.GetValue($i) }; $rows += , $row }
        $reader.Close(); , $rows
    }
    $command = $link.CreateCommand()
    $command.CommandText = @{ refresh = @{ type = "full"; objects = @(@{ database = $model }) } } | ConvertTo-Json -Depth 5
    $command.ExecuteNonQuery() | Out-Null
    "Data loaded"

    $measures = (Ask 'SELECT [Name] FROM $SYSTEM.TMSCHEMA_MEASURES') | ForEach-Object { $_["Name"] }
    $answers = foreach ($choice in @("India", 2025), @("Germany", 1995), @("United States", 1900), @("Kosovo", 2020), @("India", 2022)) {
        $values = [ordered]@{}
        foreach ($name in $measures) {
            $query = "EVALUATE ROW(""v"", CALCULATE([$name], Country[Country] = ""$($choice[0])"", 'Year'[Year] = $($choice[1])))"
            try { $v = (Ask $query)[0]["v"]; $values[$name] = if ($v -is [DBNull]) { $null } else { $v } } catch { $values[$name] = "ERROR: $($_.Exception.Message)" }
        }
        [ordered]@{ country = $choice[0]; year = $choice[1]; values = $values }
    }
    $world = [ordered]@{}
    foreach ($name in $measures) { $v = (Ask "EVALUATE ROW(""v"", CALCULATE([$name], 'Year'[Year] = 2025))")[0]["v"]; $world[$name] = if ($v -is [DBNull]) { $null } else { $v } }
    $top = (Ask "EVALUATE TOPN(10, ADDCOLUMNS(FILTER(VALUES(Country[Country]), CALCULATE([Rank], 'Year'[Year] = 2025) <= 10 && CALCULATE([Rank], 'Year'[Year] = 2025) >= 1), ""r"", CALCULATE([Rank], 'Year'[Year] = 2025)), [r], ASC) ORDER BY [r]") | ForEach-Object { @($_.Values)[0] }
    [ordered]@{ choices = @($answers); world = $world; largest = @($top) } | ConvertTo-Json -Depth 6 | Set-Content "$Out\dax.json"
    "Numbers saved"

    Start-Sleep 20
    powerbi-desktop screenshot-all --pid $id --output-dir "$Out\pages" --scale 2 --settle 8000 --wait-seconds 120 | Tee-Object "$Out\pages.json"
    Screen "screen-end"
}
catch { Screen "screen-error"; $_ | Out-String | Tee-Object "$Out\error.txt"; throw }
