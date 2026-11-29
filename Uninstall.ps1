# Remove a Tarefa Agendada do OneDrive Guardian. Não mexe no OneDrive nem apaga o log.
$TaskName = 'OneDrive Guardian'
if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Tarefa '$TaskName' removida."
} else { Write-Host "Tarefa '$TaskName' não estava instalada." }
