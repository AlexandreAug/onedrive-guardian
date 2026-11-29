<#
  Instala o OneDrive Guardian como Tarefa Agendada do seu usuário:
  roda ao fazer logon e a cada 5 minutos, sem janela (conhost --headless).
  Não precisa de administrador. Para remover: Uninstall.ps1
#>
param([int]$IntervaloMinutos = 5)
$ErrorActionPreference = 'Stop'

$TaskName = 'OneDrive Guardian'
$script = Join-Path $PSScriptRoot 'OneDriveGuardian.ps1'
if (-not (Test-Path $script)) { throw "Não encontrei $script" }
Get-ChildItem $PSScriptRoot -Filter *.ps1 | Unblock-File -ErrorAction SilentlyContinue

$ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$conhost = Join-Path $env:WINDIR 'System32\conhost.exe'
$psArgs = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$script`""
# conhost --headless evita qualquer janela piscando (inclusive com o Windows Terminal como padrão)
$action = New-ScheduledTaskAction -Execute $conhost -Argument "--headless `"$ps`" $psArgs" -WorkingDirectory $PSScriptRoot

$user = "$env:USERDOMAIN\$env:USERNAME"
$interval = New-TimeSpan -Minutes $IntervaloMinutos
# Gatilho 1: ao fazer logon (com repetição).
$tLogon = New-ScheduledTaskTrigger -AtLogOn -User $user
$tLogon.Delay = 'PT2M'
$tLogon.Repetition = (New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval $interval).Repetition
# Gatilho 2: a partir de agora, repetindo para sempre. Sem ele a repetição do gatilho
# de logon só começa no próximo logon, e a tarefa não roda de novo até lá.
$tNow = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval $interval
$trigger = @($tLogon, $tNow)

$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
    -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 10) -Hidden
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal `
    -Description 'Monitora o OneDrive pessoal e o reinicia em segundo plano quando fica travado. Log em OneDriveGuardian-log.txt' -Force | Out-Null

Start-ScheduledTask -TaskName $TaskName
$cfg = Get-Content (Join-Path $PSScriptRoot 'config.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$stamp = (Get-Date).ToString($cfg.FormatoDataLog, [Globalization.CultureInfo]::InvariantCulture)
Add-Content (Join-Path $PSScriptRoot $cfg.ArquivoLog) "$stamp | INSTALADO | tarefa '$TaskName' a cada $IntervaloMinutos min. Modo simulação: $($cfg.ModoSimulacao)" -Encoding UTF8
Write-Host "Instalado. A tarefa '$TaskName' roda a cada $IntervaloMinutos min. Modo simulação: $($cfg.ModoSimulacao)"
