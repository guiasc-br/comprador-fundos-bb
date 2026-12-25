<#
.SYNOPSIS
  Configura a atualizacao diaria automatica dos fundos BB e indices no Agendador de Tarefas do Windows.
.DESCRIPTION
  Cria a tarefa agendada 'BBFundosComparador_SyncDiario' executando todos os dias as 09:00 e 19:00
  (e automaticamente ao fazer logon caso o computador estivesse desligado).
#>
param(
    [switch]$Remover
)

$TaskName = "BBFundosComparador_SyncDiario"
$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$SyncScript = Join-Path $RootDir "sync-data.ps1"

if ($Remover) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    Write-Host "Tarefa agendada '$TaskName' removida." -ForegroundColor Yellow
    exit 0
}

$action = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$SyncScript`" -Quiet"

$triggerMorning = New-ScheduledTaskTrigger -Daily -At 09:00
$triggerEvening = New-ScheduledTaskTrigger -Daily -At 19:00

$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 10)

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $action `
    -Trigger @($triggerMorning, $triggerEvening) `
    -Settings $settings `
    -Description "Atualiza diariamente as cotas e rentabilidades de todos os fundos do Banco do Brasil e indices (CDI, IPCA, Poupanca, Ibovespa)." `
    -Force | Out-Null

Write-Host ""
Write-Host "Atualizacao diaria agendada com sucesso!" -ForegroundColor Green
Write-Host "Tarefa: $TaskName"
Write-Host "Horarios: Todos os dias as 09:00 e 19:00 (com recuperacao se o PC estiver desligado)."
Write-Host "Para remover no futuro: powershell -ExecutionPolicy Bypass -File agendar-atualizacao-diaria.ps1 -Remover"
