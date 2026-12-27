# Opens the report in Power BI Desktop, loads the data, asks the model for its numbers and takes a picture of each page.
# Made for the GitHub workflow "Power BI Desktop". Everything it finds goes into the folder $Out.
# With -Web it does what a visitor does: it presses Refresh and lets the report read its data from GitHub.
param([string]$Out = "out", [switch]$Web)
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

# The picture tool photographs what is on the screen, so the screen has to be large and free of tips.
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class Display {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
    public struct Mode {
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string Device;
        public short SpecVersion, DriverVersion, Size, DriverExtra; public int Fields, X, Y, Orientation, FixedOutput;
        public short Color, Duplex, YResolution, TTOption, Collate;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string Form;
        public short LogPixels; public int BitsPerPel, Width, Height, Flags, Frequency, IcmMethod, IcmIntent, MediaType, DitherType, Reserved1, Reserved2, PanningWidth, PanningHeight;
    }
    [DllImport("user32.dll", CharSet = CharSet.Ansi)] static extern bool EnumDisplaySettings(string device, int mode, ref Mode m);
    [DllImport("user32.dll", CharSet = CharSet.Ansi)] static extern int ChangeDisplaySettings(ref Mode m, int flags);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr window, int how);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr window);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] static extern void mouse_event(int what, int x, int y, int data, IntPtr extra);
    public static void Click(double x, double y) { SetCursorPos((int)x, (int)y); mouse_event(2, 0, 0, 0, IntPtr.Zero); mouse_event(4, 0, 0, 0, IntPtr.Zero); }
    public static string Largest() {
        Mode best = new Mode(), m = new Mode(); m.Size = (short)Marshal.SizeOf(m);
        for (int i = 0; EnumDisplaySettings(null, i, ref m); i++) if (m.Width <= 2560 && (long)m.Width * m.Height > (long)best.Width * best.Height) best = m;
        return best.Width + " x " + best.Height + ", result " + ChangeDisplaySettings(ref best, 0);
    }
}
"@
"Screen: $([Display]::Largest())"

function CloseTips($id) {
    $window = (Get-Process -Id $id).MainWindowHandle
    [Display]::ShowWindow($window, 3) | Out-Null
    [Display]::SetForegroundWindow($window) | Out-Null
    $buttons = New-Object System.Windows.Automation.PropertyCondition ([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
    foreach ($round in 1..3) {
        Start-Sleep 3
        foreach ($b in [System.Windows.Automation.AutomationElement]::FromHandle($window).FindAll("Descendants", $buttons)) {
            # The X at the top of the window has the same name as the X of a tip.
            if ($b.Current.Name -match "^(Close|Dismiss|Got it|Not now)" -and $b.Current.BoundingRectangle.Top -gt 40) {
                "Closing a tip: $($b.Current.Name) at $($b.Current.BoundingRectangle)"
                try { $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch { "  did not work: $($_.Exception.Message)" }
            }
        }
    }
}

# Presses the first button whose name fits, in any window of Power BI Desktop.
function Press($id, $name) {
    $own = New-Object System.Windows.Automation.PropertyCondition ([System.Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$id)
    $button = New-Object System.Windows.Automation.PropertyCondition ([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
    foreach ($window in [System.Windows.Automation.AutomationElement]::RootElement.FindAll("Children", $own)) {
        foreach ($b in $window.FindAll("Descendants", $button)) {
            if ($b.Current.Name -match $name -and $b.Current.IsEnabled) {
                try { $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke(); "Pressed $($b.Current.Name) in $($window.Current.Name)"; return } catch { "Could not press $($b.Current.Name)" }
            }
        }
    }
    "No button like $name"
}

# Power BI asks how to sign in to the web address. "Anonymous" is already chosen, so only Connect is left to press.
function Connect {
    $before = [Display]::GetForegroundWindow()
    $dialog = [System.Windows.Automation.AutomationElement]::FromHandle($before)
    $area = $dialog.Current.BoundingRectangle
    "In front: '$($dialog.Current.Name)' at $area"
    $all = $dialog.FindAll("Descendants", [System.Windows.Automation.Condition]::TrueCondition)
    $connect = $all | Where-Object { $_.Current.Name -eq "Connect" } | Select-Object -First 1
    if ($connect) {
        $b = $connect.Current.BoundingRectangle
        "Clicking Connect at $b"
        [Display]::Click($b.X + $b.Width / 2, $b.Y + $b.Height / 2)
    }
    else {
        "Connect is not in the list, pressing Enter. The list: $(($all | ForEach-Object { $_.Current.Name } | Where-Object { $_ } | Select-Object -First 25) -join ' | ')"
        (New-Object -ComObject WScript.Shell).SendKeys("{ENTER}")
    }
    Start-Sleep 4
    if ([Display]::GetForegroundWindow() -eq $before -and $area.Width -lt 1000) {
        "Still open, clicking where the button is drawn"
        [Display]::Click($area.Right - 134, $area.Bottom - 41)
        Start-Sleep 4
    }
}

# The report reads its data from the web. Here it reads the files of this checkout, so that new data is tested before it is online.
$file = "$root\report\CO2 emissions.SemanticModel\definition\expressions.tmdl"
$text = [IO.File]::ReadAllText($file) -replace '"https://raw[^"]*"', "`"$root\data\`""
if (-not $Web) { [IO.File]::WriteAllText($file, $text) }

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
    if ($Web) {
        CloseTips $id
        Press $id "^Refresh now$|^Refresh$"
        Start-Sleep 12
        Screen "web-asked"
        Connect
        Screen "web-connected"
        foreach ($try in 1..24) { Start-Sleep 5; $n = try { (Ask "EVALUATE ROW(""n"", COUNTROWS(Emissions))")[0]["n"] } catch { 0 }; if ($n -gt 0) { break } }
        Screen "web-loaded"
        if (-not ($n -gt 0)) { throw "No data came from the web. See web-asked.png and web-loaded.png." }
        "$n rows of emissions came from the web"
    }
    else {
        $command = $link.CreateCommand()
        $command.CommandText = @{ refresh = @{ type = "full"; objects = @(@{ database = $model }) } } | ConvertTo-Json -Depth 5
        $command.ExecuteNonQuery() | Out-Null
    }
    "Data loaded"

    # A measure that cannot be worked out is written down with the reason. The tests fail on it later.
    $measures = [ordered]@{}
    Ask 'SELECT [Name], [Expression] FROM $SYSTEM.TMSCHEMA_MEASURES' | ForEach-Object { $_ } | ForEach-Object { $measures[$_["Name"]] = $_["Expression"] }
    function Value($name, $filters) {
        try { $v = (Ask "EVALUATE ROW(""v"", CALCULATE([$name], $filters))")[0]["v"]; if ($v -is [DBNull]) { $null } else { $v } }
        catch {
            $reason = $_.Exception.Message
            try { Ask "EVALUATE ROW(""v"", $($measures[$name]))" | Out-Null } catch { $reason = $_.Exception.Message }
            "ERROR: $reason"
        }
    }
    $answers = foreach ($choice in @("India", 2025), @("Germany", 1995), @("United States", 1900), @("Kosovo", 2020), @("India", 2022)) {
        $values = [ordered]@{}
        foreach ($name in $measures.Keys) { $values[$name] = Value $name "Country[Country] = ""$($choice[0])"", 'Year'[Year] = $($choice[1])" }
        [ordered]@{ country = $choice[0]; year = $choice[1]; values = $values }
    }
    $world = [ordered]@{}
    foreach ($name in $measures.Keys) { $world[$name] = Value $name "'Year'[Year] = 2025" }
    $world.GetEnumerator() | Where-Object { "$($_.Value)".StartsWith("ERROR") } | ForEach-Object { "$($_.Key): $($_.Value)" }
    $ranks = Ask "EVALUATE CALCULATETABLE(ADDCOLUMNS(VALUES(Country[Country]), ""r"", [Rank]), 'Year'[Year] = 2025)" | ForEach-Object { $_ }
    $top = $ranks | Where-Object { $_["r"] -ge 1 -and $_["r"] -le 10 } | Sort-Object { $_["r"] } | ForEach-Object { $_["Country[Country]"] ?? @($_.Values)[0] }
    [ordered]@{ choices = @($answers); world = $world; largest = @($top) } | ConvertTo-Json -Depth 6 | Set-Content "$Out\dax.json"
    "Numbers saved"

    CloseTips $id
    Start-Sleep 10
    Screen "screen-ready"
    # The first round only walks through the pages, so that no chart is still selected in the second.
    powerbi-desktop screenshot-all --pid $id --output-dir "$env:TEMP\pages" --scale 1 --settle 4000 --wait-seconds 120 | Out-Null
    powerbi-desktop screenshot-all --pid $id --output-dir "$Out\pages" --scale 2 --settle 8000 --wait-seconds 120 | Tee-Object "$Out\pages.json"
    Screen "screen-end"
}
catch { Screen "screen-error"; $_ | Out-String | Tee-Object "$Out\error.txt"; throw }
