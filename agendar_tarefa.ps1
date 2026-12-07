<#
Registra (ou atualiza) a tarefa "Karamello Pipeline" no Agendador de Tarefas do Windows.

Uso (PowerShell, na pasta do projeto):
    powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1                # todo dia as 06:00
    powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1 -Horario 05:30
    powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1 -Remover

A tarefa roda com o seu usuario, apenas quando ele estiver logado (nao precisa de senha
nem de administrador). Se o PC estiver desligado no horario, roda assim que possivel.
#>
param(
    [string]$Horario = "06:00",
    [string]$Nome = "Karamello Pipeline",
    [switch]$Remover
)

$ErrorActionPreference = "Stop"

if ($Remover) {
    Unregister-ScheduledTask -TaskName $Nome -Confirm:$false
    Write-Host "Tarefa '$Nome' removida."
    return
}

$raiz = $PSScriptRoot
$bat = Join-Path $raiz "run_pipeline.bat"
if (-not (Test-Path $bat)) { throw "Nao encontrei $bat" }
if (-not (Test-Path (Join-Path $raiz ".venv\Scripts\python.exe"))) { throw "Nao encontrei o .venv em $raiz" }

$acao = New-ScheduledTaskAction -Execute $bat -WorkingDirectory $raiz
$gatilho = New-ScheduledTaskTrigger -Daily -At $Horario
$config = New-ScheduledTaskSettingsSet `
    -StartWhenAvailable `
    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -RunOnlyIfNetworkAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Hours 3) `
    -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $Nome -Action $acao -Trigger $gatilho -Settings $config -Principal $principal `
    -Description "Extrai do Microvix e gera os relatorios Karamello (run_pipeline.py). Logs em $raiz\logs" `
    -Force | Out-Null

Write-Host "Tarefa '$Nome' agendada para todo dia as $Horario."
Write-Host "Rodar agora:   Start-ScheduledTask -TaskName '$Nome'"
Write-Host "Ver resultado: Get-ScheduledTaskInfo -TaskName '$Nome'"
Write-Host "  LastTaskResult: 0 = sucesso, 3 = concluido com alertas, 1 = alguma etapa falhou, 2 = ja estava rodando"
