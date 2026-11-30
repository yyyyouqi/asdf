param(
    [Parameter(Mandatory)][string]$SourceDir,
    [Parameter(Mandatory)][string]$Pandoc,
    [string]$Python = (Get-Command python.exe -ErrorAction Stop).Source,
    [switch]$RunOnce
)
$ErrorActionPreference = 'Stop'
$installDir = Join-Path $env:LOCALAPPDATA 'ThesisTextMirror'
$taskName = 'asdf-thesis-text-mirror'

if ($RunOnce) {
    $log = Join-Path $installDir 'sync.log'
    $priorPolicy = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    & $Python -X utf8 (Join-Path $installDir 'mirror_thesis.py') --source-dir $SourceDir --pandoc $Pandoc --publish-state-dir $installDir *> $log
    $result = $LASTEXITCODE
    $ErrorActionPreference = $priorPolicy
    if ($result -ne 0) {
        Copy-Item -LiteralPath $log -Destination (Join-Path $installDir 'last-error.log') -Force
    }
    exit $result
}

$SourceDir = (Resolve-Path -LiteralPath $SourceDir).Path
$Pandoc = (Resolve-Path -LiteralPath $Pandoc).Path
$Python = (Resolve-Path -LiteralPath $Python).Path
if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
    throw "Task already exists: $taskName"
}
New-Item -ItemType Directory -Path $installDir -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'mirror_thesis.py') -Destination $installDir -Force
$runner = Join-Path $installDir 'install_thesis_mirror.ps1'
Copy-Item -LiteralPath $PSCommandPath -Destination $runner -Force
$runtime = Join-Path $installDir 'pandoc.exe'
if ($Pandoc -ne $runtime) { Copy-Item -LiteralPath $Pandoc -Destination $runtime -Force }
$arguments = '-NoProfile -NonInteractive -WindowStyle Hidden -File "{0}" -RunOnce -SourceDir "{1}" -Pandoc "{2}" -Python "{3}"' -f $runner, $SourceDir, $runtime, $Python
$action = New-ScheduledTaskAction -Execute (Join-Path $PSHOME 'powershell.exe') -Argument $arguments -WorkingDirectory $installDir
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5)
$identity = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$principal = New-ScheduledTaskPrincipal -UserId $identity -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 4)
Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Description 'Sync authoritative Word documents and verified Markdown mirrors to yyyyouqi/asdf.' | Out-Null
