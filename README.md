# OneDrive Guardian

Monitor para Windows 11 que detecta quando o OneDrive pessoal fica travado em
"Buscando alterações" ou parado sem enviar arquivos e o reinicia em segundo
plano, sem janelas nem notificações. Antes, confere se o reinício não põe dados
em risco.

Versão atual: **0.4** (histórico em [CHANGELOG.txt](CHANGELOG.txt)).

Feito em PowerShell 5.1, que já vem no Windows. Não precisa instalar nada.

## Como funciona

A cada 5 minutos, uma Tarefa Agendada do seu usuário roda `OneDriveGuardian.ps1` uma vez:

1. Se o OneDrive estiver fechado, abre com `OneDrive.exe /background`.
2. **Arquivo sentinela** (sinal principal): mantém um arquivo minúsculo em
   `OneDrive\.onedrive-guardian\sentinela.txt`, reescrito a cada 15 min depois de
   sincronizado. Se ele não subir para a nuvem, o OneDrive não está enviando arquivos.
3. **Relatório do OneDrive** (`%LOCALAPPDATA%\Microsoft\OneDrive\logs\Personal\SyncDiagnostics.log`):
   usado só quando é recente (menos de 20 min), porque o OneDrive pode passar muito tempo sem
   reescrevê-lo. Conta como travado se houver envios pendentes sem progresso ou se o próprio
   OneDrive detectar travamento.
4. **Envio em andamento:** se o OneDrive leu muitos dados do disco desde a última verificação
   (`MBLidosPor5MinIndicaEnvio`), ele está enviando arquivos, e o tempo "travado" é zerado.
5. Depois de `MinutosTravadoAntesDeAgir` minutos travado, faz as checagens de segurança:
   - Word, Excel ou PowerPoint com alterações não salvas: **adia**. Se não conseguir
     perguntar ao Office, também adia.
   - Download em andamento: **adia**.
   - Documento (Word, Excel, PowerPoint, PDF...) da pasta OneDrive alterado nos últimos 2 minutos: **adia**.
     Pastas de programação (`node_modules`, `.git` etc.) são ignoradas.
6. Se tudo estiver seguro, fecha o OneDrive do jeito normal (`/shutdown`, que termina
   o que está fazendo) e reabre com `/background`. Se ele não fechar sozinho, **não força**
   (a menos que `ForcarFechamentoSeNaoFechar` seja `true`).
7. No máximo `MaxReiniciosPor24h` reinícios em 24 h, com intervalo mínimo entre eles.
   Depois disso, só registra no log que precisa de verificação manual.
   Adiamentos vão para o log no máximo a cada 30 min.

Reiniciar o OneDrive não apaga arquivos locais. O que estava pendente continua no
disco e é enviado quando ele volta.

## Log

`OneDriveGuardian-log.txt`, ao lado do script. Uma linha por ação:

```
11/29/2026 06:15 PM | REINICIOU ONEDRIVE | travado há 64 min sem progresso: varredura ativa (scanState=1). Reaberto: sim
11/29/2026 07:40 PM | REINÍCIO ADIADO | ... documento(s) do Office com alterações não salvas: WINWORD: C:\...\Tese.docx
```

O formato da data fica em `FormatoDataLog` no `config.json`.

## Instalar

1. Copie a pasta para um lugar **fora** do OneDrive, por exemplo `C:\Users\<você>\Desktop\OD_OPT`.
2. Revise o `config.json`. Ele começa em `"ModoSimulacao": true`, que só registra o que faria.
3. No PowerShell, dentro da pasta:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\Install.ps1
   ```
4. Depois de 1 ou 2 dias olhando o log, mude `ModoSimulacao` para `false`.

Remover: `powershell -ExecutionPolicy Bypass -File .\Uninstall.ps1`

## Diagnóstico

```powershell
powershell -ExecutionPolicy Bypass -File .\OneDriveGuardian.ps1 -Diagnostico
```

Não altera nada. Mostra o estado do OneDrive, as maiores pastas, pastas de
desenvolvimento dentro do OneDrive (`node_modules`, `.git` etc.), cópias de
conflito (`nome-NOMEDOPC.docx`) e documentos do Office não salvos. Grava tudo em `Diagnostico-<data>.txt`.
