#Requires -Version 5.1
param(
    [string]$AssemblyPath = (Join-Path $PSScriptRoot '..\bin\Release\net48\OofManager.exe')
)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -eq 'Core') {
    throw 'Run this script with Windows PowerShell (powershell.exe) for .NET Framework 4.8.'
}

$assembly = [Reflection.Assembly]::LoadFrom((Resolve-Path $AssemblyPath).Path)
$assemblyDirectory = Split-Path $assembly.Location
# The PowerShell host does not apply OofManager.exe.config binding redirects.
$resolver = [ResolveEventHandler] {
    param($sender, $eventArgs)
    $name = New-Object Reflection.AssemblyName($eventArgs.Name)
    $path = Join-Path $assemblyDirectory ($name.Name + '.dll')
    if (Test-Path -LiteralPath $path) {
        return [Reflection.Assembly]::LoadFrom($path)
    }
    return $null
}
[AppDomain]::CurrentDomain.add_AssemblyResolve($resolver)
$compiler = New-Object CodeDom.Compiler.CompilerParameters
$null = $compiler.ReferencedAssemblies.Add($assembly.Location)
Add-Type -CompilerParameters $compiler -TypeDefinition @'
using System;
using System.Collections.Generic;
using OofManager.Wpf.Services;

public sealed class CloudScheduleTestPreferences : IPreferencesService
{
    private readonly Dictionary<string, object> values = new Dictionary<string, object>();
    public bool GetBool(string key, bool fallback)
    {
        object value;
        return values.TryGetValue(key, out value) ? (bool)value : fallback;
    }
    public int GetInt(string key, int fallback)
    {
        object value;
        return values.TryGetValue(key, out value) ? (int)value : fallback;
    }
    public string GetString(string key, string fallback = null)
    {
        object value;
        return values.TryGetValue(key, out value) ? (string)value : fallback;
    }
    public void Set(string key, bool value) { values[key] = value; }
    public void Set(string key, int value) { values[key] = value; }
    public void Set(string key, string value) { values[key] = value; }
    public IDisposable BeginBatch() { return new Batch(); }
    private sealed class Batch : IDisposable { public void Dispose() { } }
}

public sealed class SynchronousTestProgress : IProgress<string>
{
    public readonly List<string> Lines = new List<string>();
    public void Report(string value) { Lines.Add(value); }
}
'@

function Assert-Equal($Actual, $Expected, [string]$Message) {
    if ($Actual -cne $Expected) {
        throw "${Message}: expected '$Expected', got '$Actual'."
    }
}

function Read-Definition($Definition) {
    $json = @{ Outcome = 'Success'; Definition = $Definition } | ConvertTo-Json -Depth 100
    $method = [OofManager.Wpf.Services.PowerAutomateService].GetMethod('ParseDefinitionResult', [Reflection.BindingFlags]'NonPublic,Static')
    $result = $method.Invoke($null, @([string]$json, 0, 'OOF regression test'))
    Assert-Equal $result.Outcome.ToString() 'Success' 'Definition parsing'
    return $result
}

$prefs = New-Object CloudScheduleTestPreferences
foreach ($day in [Enum]::GetValues([DayOfWeek])) {
    $prefs.Set("WorkSchedule.$day", $day -notin @([DayOfWeek]::Saturday, [DayOfWeek]::Sunday))
}
$prefs.Set('WorkSchedule.StartMinutes', 9 * 60)
$prefs.Set('WorkSchedule.EndMinutes', 18 * 60)
$prefs.Set('WorkSchedule.Wednesday.EndMinutes', 17 * 60 + 30)
$schedule = New-Object OofManager.Wpf.Services.WorkScheduleSnapshot($prefs)
$zipPath = Join-Path ([IO.Path]::GetTempPath()) ("OofManager-Test-" + [Guid]::NewGuid() + '.zip')

try {
    $null = [OofManager.Wpf.Services.CloudSchedulePackageGenerator]::Generate(
        $schedule, 'test@example.com', 'Internal reply', 'External reply', $true, $true, $zipPath)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        $entry = @($zip.Entries | Where-Object { $_.FullName -like 'Workflows/*.json' })
        Assert-Equal $entry.Count 1 'Workflow count'
        $reader = New-Object IO.StreamReader($entry[0].Open())
        try { $flow = $reader.ReadToEnd() | ConvertFrom-Json } finally { $reader.Dispose() }
    }
    finally { $zip.Dispose() }

    $definition = $flow.properties.definition
    $recurrence = $definition.triggers.Recurrence.recurrence
    Assert-Equal $recurrence.frequency 'Day' 'Daily frequency'
    Assert-Equal $recurrence.interval 1 'Daily interval'
    Assert-Equal (@($recurrence.schedule.hours) -join ',') '17' 'Earliest end hour'
    Assert-Equal (@($recurrence.schedule.minutes) -join ',') '30' 'Earliest end minute'
    Assert-Equal ($recurrence.schedule.PSObject.Properties.Name -contains 'weekDays') $false 'No workday filter'
    Assert-Equal $recurrence.timeZone ([TimeZoneInfo]::Local.Id) 'Local time zone'
    Assert-Equal $definition.parameters._oofmgr_source.defaultValue.days.Saturday.workday $false 'Saturday remains off'
    Assert-Equal $definition.parameters._oofmgr_source.defaultValue.days.Sunday.workday $false 'Sunday remains off'

    $parsed = Read-Definition $definition
    Assert-Equal (($parsed.TriggerDays | Sort-Object) -join ',') 'Sunday,Monday,Tuesday,Wednesday,Thursday,Friday,Saturday' 'Daily trigger coverage'
    Assert-Equal $parsed.PerDaySchedule[[DayOfWeek]::Saturday].IsWorkday $false 'Parsed workdays independent of trigger'

    # Check the generated action's lookup tables, not just the desktop schedule.
    $timestampBuilder = [OofManager.Wpf.Services.CloudSchedulePackageGenerator].GetMethod('BuildPerDowTimestampExpression', [Reflection.BindingFlags]'NonPublic,Static')
    $expectedStart = $timestampBuilder.Invoke($null, @(
        [int[]]@(-2, 0, 0, 0, 0, 0, -1),
        [int[]]@(18, 18, 18, 17, 18, 18, 18),
        [int[]]@(0, 0, 0, 30, 0, 0, 0), [TimeZoneInfo]::Local.Id))
    $expectedEnd = $timestampBuilder.Invoke($null, @(
        [int[]]@(1, 1, 1, 1, 1, 3, 2),
        [int[]]@(9, 9, 9, 9, 9, 9, 9),
        [int[]]@(0, 0, 0, 0, 0, 0, 0), [TimeZoneInfo]::Local.Id))
    $action = $definition.actions.'Set up automatic replies (V2)'.inputs.parameters
    Assert-Equal $action.'body/automaticRepliesSetting/status' 'scheduled' 'OOF restoration'
    Assert-Equal $action.'body/automaticRepliesSetting/scheduledStartDateTime/dateTime' ("@{$expectedStart}") 'Weekend start anchored to Friday end'
    Assert-Equal $action.'body/automaticRepliesSetting/scheduledEndDateTime/dateTime' ("@{$expectedEnd}") 'Weekend end anchored to Monday start'

    foreach ($date in @([datetime]'2026-10-24T17:30:00', [datetime]'2026-10-25T17:30:00')) {
        $window = $schedule.ComputeNextOffHoursWindow($date)
        Assert-Equal $window.Item1.DateTime ([datetime]'2026-10-23T18:00:00') 'Weekend desktop start'
        Assert-Equal $window.Item2.DateTime ([datetime]'2026-10-26T09:00:00') 'Weekend desktop end'
    }

    $recurrence.frequency = 'Week'
    $recurrence.schedule | Add-Member NoteProperty weekDays @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday')
    $legacy = Read-Definition $definition
    Assert-Equal $legacy.TriggerDays.Count 5 'Legacy workday-only trigger remains detectable'
    $recurrence.schedule.weekDays = @('Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday')
    Assert-Equal (Read-Definition $definition).TriggerDays.Count 7 'Legacy seven-day weekly trigger'
    $recurrence.schedule.PSObject.Properties.Remove('weekDays')
    $recurrence.frequency = 'Day'
    $recurrence.interval = 2
    Assert-Equal (Read-Definition $definition).TriggerDays.Count 0 'Every-other-day trigger is not daily'

    $guideBuilder = [OofManager.Wpf.Services.CloudScheduleGuideGenerator].GetMethod('Build', [Reflection.BindingFlags]'NonPublic,Static')
    $guide = $guideBuilder.Invoke($null, @($schedule.PSObject.BaseObject, 'test@example.com', 'Internal', 'External', $true))
    Assert-Equal ($guide -match 'runs every day at the earliest configured workday end time') $true 'Manual guide matches recurrence'

    # Verify PowerAutomateService embedded script syntax, command resolution, and batch/progress helpers.
    $paManifest = Import-PowerShellDataFile (Join-Path $PSScriptRoot '..\Modules\Microsoft.PowerApps.PowerShell\1.0.45\Microsoft.PowerApps.PowerShell.psd1')
    $paExportedCommands = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($fn in $paManifest.FunctionsToExport) { $null = $paExportedCommands.Add($fn) }

    function Assert-EmbeddedScriptCommandsResolved($Ast, [string]$ScriptLabel) {
        $defined = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        $Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) |
            ForEach-Object { $null = $defined.Add($_.Name) }
        $cmds = $Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) |
            ForEach-Object { $_.GetCommandName() } | Where-Object { $_ } | Sort-Object -Unique
        $unresolved = @()
        foreach ($c in $cmds) {
            if ($defined.Contains($c) -or $paExportedCommands.Contains($c)) { continue }
            if (Get-Command $c -ErrorAction SilentlyContinue) { continue }
            $unresolved += $c
        }
        Assert-Equal ($unresolved -join ',') '' "$ScriptLabel unresolved commands"
    }

    $buildScriptMethod = [OofManager.Wpf.Services.PowerAutomateService].GetMethod('BuildScript', [Reflection.BindingFlags]'NonPublic,Static')
    $paScript = [string]$buildScriptMethod.Invoke($null, @())
    $tokens = $null
    $parseErrors = $null
    $paAst = [System.Management.Automation.Language.Parser]::ParseInput($paScript, [ref]$tokens, [ref]$parseErrors)
    Assert-Equal $parseErrors.Count 0 'PowerAutomateService.BuildScript PowerShell syntax'
    Assert-EmbeddedScriptCommandsResolved $paAst 'PowerAutomateService.BuildScript'

    $buildImportScriptMethod = [OofManager.Wpf.Services.PowerAutomateService].GetMethod('BuildImportScript', [Reflection.BindingFlags]'NonPublic,Static')
    $paImportScript = [string]$buildImportScriptMethod.Invoke($null, @())
    $importTokens = $null
    $importParseErrors = $null
    $paImportAst = [System.Management.Automation.Language.Parser]::ParseInput($paImportScript, [ref]$importTokens, [ref]$importParseErrors)
    Assert-Equal $importParseErrors.Count 0 'PowerAutomateService.BuildImportScript PowerShell syntax'
    Assert-EmbeddedScriptCommandsResolved $paImportAst 'PowerAutomateService.BuildImportScript'
    Assert-Equal ($paImportScript.Contains("'--publish-changes'")) $false 'BuildImportScript omits --publish-changes'
    Assert-Equal ($paImportScript.Contains("'--activate-plugins'")) $false 'BuildImportScript omits --activate-plugins'

    # Execute the script's Resolve-FlowEnvironment and Read-HttpErrorDetail helpers in isolation.
    $resolveFnAst = $paAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Resolve-FlowEnvironment' }, $true) | Select-Object -First 1
    Assert-Equal ($resolveFnAst -ne $null) $true 'BuildScript defines Resolve-FlowEnvironment'
    $resolveTest = [scriptblock]::Create($resolveFnAst.Extent.Text + "`r`n" + @'
$savedSession = $global:currentSession
try {
    $global:currentSession = @{ selectedEnvironment = 'env-session' }
    $r1 = Resolve-FlowEnvironment 'env-explicit'
    $r2 = Resolve-FlowEnvironment ''
    $global:currentSession = $null
    $r3 = Resolve-FlowEnvironment $null
    return @($r1, $r2, $r3)
} finally {
    $global:currentSession = $savedSession
}
'@).Invoke()
    Assert-Equal ($resolveTest -join '|') 'env-explicit|env-session|~default' 'Resolve-FlowEnvironment resolution order'

    $errFnAst = $paAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Read-HttpErrorDetail' }, $true) | Select-Object -First 1
    Assert-Equal ($errFnAst -ne $null) $true 'BuildScript defines Read-HttpErrorDetail'
    $tcp = [System.Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, 0)
    $tcp.Start(); $testPort = $tcp.LocalEndpoint.Port; $tcp.Stop()
    $listener = New-Object System.Net.HttpListener
    $listener.Prefixes.Add("http://127.0.0.1:$testPort/")
    $listener.Start()
    try {
        . ([scriptblock]::Create($errFnAst.Extent.Text))
        $req400 = [System.Net.HttpWebRequest]::Create("http://127.0.0.1:$testPort/start")
        $req400.Method = 'POST'; $req400.ContentLength = 0
        $t400 = $req400.GetResponseAsync()
        $ctx400 = $listener.GetContext()
        $ctx400.Response.StatusCode = 400
        $b400 = [Text.Encoding]::UTF8.GetBytes('{"error":{"code":"ConnectionNotFound","message":"Unbound connection"}}')
        $ctx400.Response.ContentLength64 = $b400.Length
        $ctx400.Response.OutputStream.Write($b400, 0, $b400.Length)
        $ctx400.Response.Close()
        $err400 = $null
        try { $null = $t400.GetAwaiter().GetResult() } catch {
            $ex = $_.Exception; if ($ex.InnerException) { $ex = $ex.InnerException }
            $err400 = Read-HttpErrorDetail $ex
        }
        Assert-Equal $err400.IsConnectionError $true 'HTTP 400 connection error detected'
        Assert-Equal ($err400.Message -like '*ConnectionNotFound*') $true 'HTTP 400 error body preserved'

        $req500 = [System.Net.HttpWebRequest]::Create("http://127.0.0.1:$testPort/start")
        $req500.Method = 'POST'; $req500.ContentLength = 0
        $t500 = $req500.GetResponseAsync()
        $ctx500 = $listener.GetContext()
        $ctx500.Response.StatusCode = 500
        $b500 = [Text.Encoding]::UTF8.GetBytes('{"error":{"code":"InternalError"}}')
        $ctx500.Response.ContentLength64 = $b500.Length
        $ctx500.Response.OutputStream.Write($b500, 0, $b500.Length)
        $ctx500.Response.Close()
        $err500 = $null
        try { $null = $t500.GetAwaiter().GetResult() } catch {
            $ex = $_.Exception; if ($ex.InnerException) { $ex = $ex.InnerException }
            $err500 = Read-HttpErrorDetail $ex
        }
        Assert-Equal $err500.IsConnectionError $false 'HTTP 500 is not misclassified as connection error'
    } finally {
        $listener.Stop(); $listener.Close()
    }

    $parseImportMethod = [OofManager.Wpf.Services.PowerAutomateService].GetMethod('ParseImportResult', [Reflection.BindingFlags]'NonPublic,Static')
    $importResultJson = @{
        Outcome = 'Success'
        Message = 'Imported'
        EnvironmentId = 'env-1'
        EnvironmentDisplayName = 'Env 1'
        InstanceUrl = 'https://org.crm.dynamics.com'
        WorkflowId = 'wf-1'
        Connections = @{ shared_office365 = 'conn-365'; shared_flowmanagement = 'conn-fm' }
        BatchItems = @(
            @{
                DisplayName = 'OofManager Weekly Schedule (Test)'
                Outcome = 'Success'
                State = 'On'
                Message = 'Power Automate flow is on.'
                FlowReference = @{ EnvironmentName = 'env-1'; FlowName = 'flow-1'; DisplayName = 'OofManager Weekly Schedule (Test)' }
            }
        )
    } | ConvertTo-Json -Depth 6 -Compress
    $importParsed = $parseImportMethod.Invoke($null, @([string]$importResultJson, 0))
    Assert-Equal $importParsed.Outcome.ToString() 'Success' 'Import result outcome'
    Assert-Equal $importParsed.BoundConnections['shared_office365'] 'conn-365' 'Import result cached office365 connection'
    Assert-Equal $importParsed.BoundConnections['shared_flowmanagement'] 'conn-fm' 'Import result cached flowmanagement connection'
    Assert-Equal $importParsed.VerifiedFlows.Count 1 'Import result verified flows count'
    Assert-Equal $importParsed.VerifiedFlows[0].State.ToString() 'On' 'Import result verified flow state'
    Assert-Equal $importParsed.VerifiedFlows[0].FlowReference.FlowName 'flow-1' 'Import result verified flow reference'

    $parseBatchMethod = [OofManager.Wpf.Services.PowerAutomateService].GetMethod('ParseBatchResult', [Reflection.BindingFlags]'NonPublic,Static')
    $batchStatusJson = @{
        Outcome = 'Success'
        Message = 'Batch flow status check complete.'
        BatchItems = @(
            @{ DisplayName = 'FlowA'; Outcome = 'Success'; State = 'On'; Message = 'On' },
            @{ DisplayName = 'FlowB'; Outcome = 'Success'; State = 'Off'; Message = 'Off' },
            @{ DisplayName = 'FlowC'; Outcome = 'NoFlowFound'; State = 'NotFound'; Message = 'Missing' }
        )
    } | ConvertTo-Json -Depth 10 -Compress
    $batchParsed = $parseBatchMethod.Invoke($null, @([string]$batchStatusJson, 0, [string[]]@('FlowA', 'FlowB', 'FlowC')))
    Assert-Equal $batchParsed.Outcome.ToString() 'Success' 'Batch status outcome'
    Assert-Equal $batchParsed.Items.Count 3 'Batch status item count'
    Assert-Equal $batchParsed.Items[0].State.ToString() 'On' 'Batch item A state'
    Assert-Equal $batchParsed.Items[1].State.ToString() 'Off' 'Batch item B state'
    Assert-Equal $batchParsed.Items[2].State.ToString() 'NotFound' 'Batch item C state'

    $progressTemp = Join-Path ([IO.Path]::GetTempPath()) ("OofManager-Progress-" + [Guid]::NewGuid() + '.log')
    try {
        $reportMethod = [OofManager.Wpf.Services.PowerAutomateService].GetMethod('ReportProgressLines', [Reflection.BindingFlags]'NonPublic,Static')
        $progressReporter = New-Object SynchronousTestProgress
        [IO.File]::AppendAllText($progressTemp, "Step 1`r`nStep 2`r`n", [Text.UTF8Encoding]::new($false))
        $args1 = [object[]]@([string]$progressTemp, [long]0, $progressReporter.PSObject.BaseObject)
        $null = $reportMethod.Invoke($null, $args1)
        $offsetAfterFirst = [long]$args1[1]
        Assert-Equal ($offsetAfterFirst -gt 0) $true 'Incremental progress offset advanced'
        Assert-Equal ($progressReporter.Lines -join '|') 'Step 1|Step 2' 'First incremental progress read'
        [IO.File]::AppendAllText($progressTemp, "Step 3`r`n", [Text.UTF8Encoding]::new($false))
        $args2 = [object[]]@([string]$progressTemp, [long]$offsetAfterFirst, $progressReporter.PSObject.BaseObject)
        $null = $reportMethod.Invoke($null, $args2)
        Assert-Equal ([long]$args2[1] -gt $offsetAfterFirst) $true 'Incremental progress offset advanced on second read'
        Assert-Equal ($progressReporter.Lines -join '|') 'Step 1|Step 2|Step 3' 'Second incremental progress read without duplicate lines'
    }
    finally {
        if (Test-Path $progressTemp) { Remove-Item -LiteralPath $progressTemp }
    }

    # Verify FlowDocumentHtml.IsEmpty fast path.
    Add-Type -AssemblyName PresentationFramework
    $emptyDoc = [OofManager.Wpf.Services.FlowDocumentHtml]::ToHtml($null)
    Assert-Equal $emptyDoc '' 'Null FlowDocument produces empty HTML'
    $flowDoc = New-Object System.Windows.Documents.FlowDocument
    Assert-Equal ([OofManager.Wpf.Services.FlowDocumentHtml]::IsEmpty($flowDoc)) $true 'Empty FlowDocument IsEmpty'
    [OofManager.Wpf.Services.FlowDocumentHtml]::Load($flowDoc, '<p>   </p>')
    Assert-Equal ([OofManager.Wpf.Services.FlowDocumentHtml]::IsEmpty($flowDoc)) $true 'Whitespace FlowDocument IsEmpty'
    [OofManager.Wpf.Services.FlowDocumentHtml]::Load($flowDoc, '<p>Hello <b>world</b></p>')
    Assert-Equal ([OofManager.Wpf.Services.FlowDocumentHtml]::IsEmpty($flowDoc)) $false 'Populated FlowDocument IsEmpty is false'

    # Verify OneDrive synced storage path resolution + legacy preferences migration + TemplateService JSON storage.
    $testRoot = Join-Path ([IO.Path]::GetTempPath()) ("OofManager-OneDriveTest-" + [Guid]::NewGuid().ToString('N'))
    $fakeOneDrive = Join-Path $testRoot 'OneDrive - Test'
    $fakeLocalApp = Join-Path $testRoot 'LocalAppData'
    $legacyOofDir = Join-Path $fakeLocalApp 'OofManager'
    try {
        $null = New-Item -ItemType Directory -Path $fakeOneDrive -Force
        $null = New-Item -ItemType Directory -Path $legacyOofDir -Force
        $legacyPrefsFile = Join-Path $legacyOofDir 'preferences.json'
        [IO.File]::WriteAllText($legacyPrefsFile, '{"WorkSchedule.Monday":true}')

        $resolvedPrefsPath = [OofManager.Wpf.Services.PreferencesService]::ResolvePreferencesFilePath($fakeOneDrive, $fakeLocalApp)
        $expectedOneDrivePrefs = Join-Path $fakeOneDrive 'OofManager\preferences.json'
        Assert-Equal $resolvedPrefsPath $expectedOneDrivePrefs 'OneDrive preferences path resolution'
        Assert-Equal (Test-Path -LiteralPath $expectedOneDrivePrefs) $true 'Legacy preferences.json auto-migrated to OneDrive'

        $templateJsonPath = Join-Path $fakeOneDrive 'OofManager\templates.json'
        $templateSvc = New-Object OofManager.Wpf.Services.TemplateService($templateJsonPath, '')
        $tpl = New-Object OofManager.Wpf.Models.OofTemplate
        $tpl.Name = 'Synced Template'
        $tpl.InternalReply = '<p>Internal</p>'
        $tpl.ExternalReply = '<p>External</p>'
        $templateSvc.SaveTemplateAsync($tpl).GetAwaiter().GetResult()
        Assert-Equal (Test-Path -LiteralPath $templateJsonPath) $true 'templates.json created in OneDrive folder'

        $templateSvc2 = New-Object OofManager.Wpf.Services.TemplateService($templateJsonPath, '')
        $allTemplates = $templateSvc2.GetAllTemplatesAsync().GetAwaiter().GetResult()
        Assert-Equal $allTemplates.Count 1 'Reloaded template count from templates.json'
        Assert-Equal $allTemplates[0].Name 'Synced Template' 'Reloaded template name from templates.json'

        # Verify cloud sidecar template embedding & parsing for both Weekly and Manual Vacation packages.
        $weeklyZipWithTpl = Join-Path $testRoot 'WeeklyWithTemplates.zip'
        $null = [OofManager.Wpf.Services.CloudSchedulePackageGenerator]::GenerateWithIdentity(
            $schedule, 'test@example.com', 'Internal', 'External', $true, $false, $weeklyZipWithTpl, $allTemplates)
        $wz = [IO.Compression.ZipFile]::OpenRead($weeklyZipWithTpl)
        try {
            $we = @($wz.Entries | Where-Object { $_.FullName -like 'Workflows/*.json' })[0]
            $wsr = New-Object IO.StreamReader($we.Open())
            try { $wFlow = $wsr.ReadToEnd() | ConvertFrom-Json } finally { $wsr.Dispose() }
        } finally { $wz.Dispose() }
        $wParsed = Read-Definition $wFlow.properties.definition
        Assert-Equal $wParsed.Templates.Count 1 'Weekly cloud sidecar template count'
        Assert-Equal $wParsed.Templates[0].Name 'Synced Template' 'Weekly cloud sidecar template name'

        $vacZipWithTpl = Join-Path $testRoot 'VacationWithTemplates.zip'
        $null = [OofManager.Wpf.Services.ManualVacationPackageGenerator]::GenerateWithIdentity(
            'test@example.com', [datetime]'2026-11-01T09:00:00', [datetime]'2026-11-02T18:00:00',
            'VacInternal', 'VacExternal', $true, 'env-1', 'flow-1', $schedule, 'WInt', 'WExt', $true, $false, $vacZipWithTpl, $allTemplates)
        $vz = [IO.Compression.ZipFile]::OpenRead($vacZipWithTpl)
        try {
            $ve = @($vz.Entries | Where-Object { $_.Name -like '*Start*' })[0]
            $vsr = New-Object IO.StreamReader($ve.Open())
            try { $vFlow = $vsr.ReadToEnd() | ConvertFrom-Json } finally { $vsr.Dispose() }
        } finally { $vz.Dispose() }
        $vParsed = Read-Definition $vFlow.properties.definition
        Assert-Equal $vParsed.Templates.Count 1 'Vacation Start cloud sidecar template count'
        Assert-Equal $vParsed.Templates[0].Name 'Synced Template' 'Vacation Start cloud sidecar template name'
    }
    finally {
        if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force }
    }

    Write-Host 'Cloud schedule regression checks passed.'
}
finally {
    [AppDomain]::CurrentDomain.remove_AssemblyResolve($resolver)
    if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath }
}
