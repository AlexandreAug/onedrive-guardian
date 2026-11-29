<#
.SYNOPSIS
  OneDrive Guardian v0.4 (histórico em CHANGELOG.txt): verifica se o OneDrive (conta pessoal) está travado em
  "buscando alterações" / sem enviar arquivos e, se estiver, reinicia o OneDrive
  em segundo plano, só depois de checar que isso não arrisca dados.

.DESCRIPTION
  Feito para rodar a cada 5 minutos pela Tarefa Agendada criada por Install.ps1.
  Cada execução faz UMA verificação e termina (não fica residente na memória).

  Fontes de informação (todas locais, somente leitura):
   - %LOCALAPPDATA%\Microsoft\OneDrive\logs\Personal\SyncDiagnostics.log
     (relatório que o próprio OneDrive grava: varredura, pendências, bytes enviados)
   - Processo OneDrive.exe (rodando ou não, uso de CPU)
   - Word/Excel/PowerPoint abertos (via COM) para achar documentos não salvos

  Parâmetros:
   -Diagnostico   Não age. Imprime um relatório completo (OneDrive, pasta, Office,
                  cópias de conflito) e grava em Diagnostico-<data>.txt.
   -ConfigPath    Caminho alternativo do config.json.
#>
[CmdletBinding()]
param(
    [switch]$Diagnostico,
    [string]$ConfigPath = ''
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2

# No PowerShell 5.1 com -File, $PSScriptRoot pode vir vazio dentro de param().
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $ConfigPath) { $ConfigPath = Join-Path $ScriptDir 'config.json' }

$Inv = [Globalization.CultureInfo]::InvariantCulture
$DiagFile = Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\logs\Personal\SyncDiagnostics.log'
$StatePath = Join-Path $ScriptDir 'state.json'

# OneDrive.exe pode estar em Program Files (instalação por máquina) ou em LOCALAPPDATA.
function Find-OneDriveExe {
    $c = @()
    $t = Get-ItemProperty 'HKCU:\Software\Microsoft\OneDrive' -Name OneDriveTrigger -ErrorAction SilentlyContinue
    if ($t) { $c += $t.OneDriveTrigger }
    $c += @(Get-Process -Name OneDrive -ErrorAction SilentlyContinue | ForEach-Object { try { $_.Path } catch { } })
    $c += (Join-Path $env:ProgramFiles 'Microsoft OneDrive\OneDrive.exe')
    $c += (Join-Path ${env:ProgramFiles(x86)} 'Microsoft OneDrive\OneDrive.exe')
    $c += (Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\OneDrive.exe')
    foreach ($x in $c) { if ($x -and (Test-Path $x)) { return $x } }
    return (Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\OneDrive.exe')
}
$OdExe = Find-OneDriveExe

# ---------------------------------------------------------------- configuração
$Defaults = @{
    ModoSimulacao = $true; MinutosTravadoAntesDeAgir = 60; MinutosEsperaAposReinicio = 90
    MaxReiniciosPor24h = 4; IniciarSeOneDriveFechado = $true
    AdiarSeOfficeComAlteracoesNaoSalvas = $true; AdiarSeArquivoModificadoNosUltimosSegundos = 120
    SegundosParaFecharOneDrive = 90; ForcarFechamentoSeNaoFechar = $false
    UsarArquivoSentinela = $true; ValoresSentinelaSincronizado = @(2)
    MBLidosPor5MinIndicaEnvio = 100
    MinutosRelatorioValido = 20
    ExtensoesVerificadasAntesDeReiniciar = @('.doc', '.docx', '.docm', '.xls', '.xlsx', '.xlsm', '.ppt', '.pptx', '.pptm', '.one', '.vsdx', '.pdf')
    PastasIgnoradas = @('node_modules', '.git', '.next', '.venv', 'venv', '__pycache__', 'bin', 'obj', '.gradle', 'target', 'slprj', '.onedrive-guardian')
    FormatoDataLog = 'MM/dd/yyyy hh:mm tt'; ArquivoLog = 'OneDriveGuardian-log.txt'
    TamanhoMaxLogMB = 5; RegistrarCadaVerificacao = $false
}
$Cfg = @{}
foreach ($k in $Defaults.Keys) { $Cfg[$k] = $Defaults[$k] }
if (Test-Path $ConfigPath) {
    $json = Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($p in $json.PSObject.Properties) { if (-not $p.Name.StartsWith('_')) { $Cfg[$p.Name] = $p.Value } }
}
$LogPath = if ([IO.Path]::IsPathRooted($Cfg.ArquivoLog)) { $Cfg.ArquivoLog } else { Join-Path $ScriptDir $Cfg.ArquivoLog }

# ---------------------------------------------------------------- log
function Write-GLog([string]$Acao, [string]$Detalhe) {
    try {
        if ((Test-Path $LogPath) -and ((Get-Item $LogPath).Length -gt ($Cfg.TamanhoMaxLogMB * 1MB))) {
            Move-Item $LogPath ($LogPath + '.old') -Force
        }
        $stamp = (Get-Date).ToString($Cfg.FormatoDataLog, $Inv)
        $prefix = if ($Cfg.ModoSimulacao -and $Acao -match 'REINIC|ABRIU|FECHOU') { '[SIMULAÇÃO] ' } else { '' }
        Add-Content -Path $LogPath -Value ("{0} | {1}{2} | {3}" -f $stamp, $prefix, $Acao, $Detalhe) -Encoding UTF8
    } catch { }
}

# ---------------------------------------------------------------- estado entre execuções
function Get-State {
    $s = @{ StuckSince = $null; LastRestarts = @(); Last = $null; LastStaleWarn = $null; LastLimitWarn = $null; LastDeferWarn = $null; CanaryWritten = $null; Io = $null; LastUploadActivity = $null }
    if (Test-Path $StatePath) {
        try {
            $j = Get-Content $StatePath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($p in $j.PSObject.Properties) { $s[$p.Name] = $p.Value }
        } catch { }
    }
    if ($null -eq $s.LastRestarts) { $s.LastRestarts = @() }
    return $s
}
function Save-State($s) { ($s | ConvertTo-Json -Depth 5) | Set-Content $StatePath -Encoding UTF8 }
function To-Date($v) { if ($null -eq $v -or "$v" -eq '') { return $null }; return [datetime]::Parse("$v", $Inv, [Globalization.DateTimeStyles]::RoundtripKind) }
function Iso([datetime]$d) { return $d.ToString('o', $Inv) }

# ---------------------------------------------------------------- leitura do OneDrive
function Get-OneDriveProcess {
    $sid = (Get-Process -Id $PID).SessionId
    return @(Get-Process -Name OneDrive -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $sid })
}

function Read-SyncDiagnostics {
    if (-not (Test-Path $DiagFile)) { return $null }
    $d = @{ _FileTime = (Get-Item $DiagFile).LastWriteTime }
    foreach ($line in (Get-Content $DiagFile -Encoding UTF8)) {
        if ($line -match '^\s*([A-Za-z_]+)\s*[=:]\s*(.*?)\s*$') { $d[$Matches[1]] = $Matches[2] }
    }
    function num($k) { if ($d.ContainsKey($k) -and $d[$k] -match '^-?\d+$') { return [int64]$d[$k] } return 0 }
    $o = [ordered]@{
        Gerado          = if ($d.ContainsKey('UtcNow')) { (To-Date $d['UtcNow']).ToLocalTime() } else { $d._FileTime }
        Pid             = num 'pid'
        UptimeSecs      = num 'uptimeSecs'
        ScanState       = num 'scanState'
        SyncProgress    = num 'syncProgressState'
        FilesToUpload   = num 'FilesToUpload'
        BytesToUpload   = num 'BytesToUpload'
        BytesUploaded   = num 'BytesUploaded'
        FilesToDownload = num 'FilesToDownload'
        ChangesToProcess= num 'ChangesToProcess'
        ChangesToSend   = num 'ChangesToSend'
        Hydrations      = num 'activeHydrations'
        Uploads         = num 'numFileUploads'
        FailedUploads   = num 'numFileFailedUploads'
        SyncStall       = num 'syncStallDetected'
        ScanStall       = num 'scanStateStallDetected'
        Files           = num 'files'
        Folders         = num 'folders'
        ScanCpuMs       = num 'totalScanCpuTimeInMs'
    }
    return [pscustomobject]$o
}

function Get-OneDriveFolder {
    $p = (Get-ItemProperty 'HKCU:\Software\Microsoft\OneDrive\Accounts\Personal' -Name UserFolder -ErrorAction SilentlyContinue)
    if ($p) { return $p.UserFolder }
    if ($env:OneDriveConsumer) { return $env:OneDriveConsumer }
    return $env:OneDrive
}

# ---------------------------------------------------------------- checagens de segurança
function Get-OfficeUnsaved {
    # Retorna lista de documentos com alterações não salvas. Se não conseguir
    # perguntar ao Office (ex.: Excel em modo de edição de célula), retorna
    # um item "INDETERMINADO" para que o reinício seja adiado por segurança.
    $res = New-Object System.Collections.Generic.List[string]
    $apps = @(
        @{ Prog = 'Word.Application';       Proc = 'WINWORD';  Coll = 'Documents' },
        @{ Prog = 'Excel.Application';      Proc = 'EXCEL';    Coll = 'Workbooks' },
        @{ Prog = 'PowerPoint.Application'; Proc = 'POWERPNT'; Coll = 'Presentations' }
    )
    foreach ($a in $apps) {
        if (-not (Get-Process -Name $a.Proc -ErrorAction SilentlyContinue)) { continue }
        try {
            $app = [Runtime.InteropServices.Marshal]::GetActiveObject($a.Prog)
            foreach ($doc in $app.($a.Coll)) {
                $saved = $doc.Saved
                if ($saved -eq $false -or $saved -eq 0) { $res.Add("$($a.Proc): $($doc.FullName)") }
            }
        } catch {
            $res.Add("$($a.Proc): INDETERMINADO ($($_.Exception.Message.Split([char]10)[0]))")
        }
    }
    return $res
}

function Get-RecentlyModified([string]$root, [int]$seconds, [int]$max = 5) {
    # Procura documentos (extensões em ExtensoesVerificadasAntesDeReiniciar) alterados
    # há menos de $seconds. Pula pastas de desenvolvimento (node_modules, .git...),
    # que mudam o tempo todo e não são o que queremos proteger.
    $found = New-Object System.Collections.Generic.List[string]
    if (-not $root -or -not (Test-Path $root)) { return $found }
    $limit = (Get-Date).AddSeconds(-$seconds)
    $exts = @($Cfg.ExtensoesVerificadasAntesDeReiniciar | ForEach-Object { "$_".ToLowerInvariant() })
    $skip = @($Cfg.PastasIgnoradas | ForEach-Object { "$_".ToLowerInvariant() })
    $stack = New-Object System.Collections.Generic.Stack[string]
    $stack.Push($root)
    while ($stack.Count -gt 0 -and $found.Count -lt $max) {
        $dir = $stack.Pop()
        try {
            foreach ($sub in [IO.Directory]::EnumerateDirectories($dir)) {
                if ($skip -notcontains ([IO.Path]::GetFileName($sub)).ToLowerInvariant()) { $stack.Push($sub) }
            }
            foreach ($f in [IO.Directory]::EnumerateFiles($dir)) {
                if ($exts -contains ([IO.Path]::GetExtension($f)).ToLowerInvariant()) {
                    if ([IO.File]::GetLastWriteTime($f) -gt $limit) { $found.Add($f); if ($found.Count -ge $max) { break } }
                }
            }
        } catch { }
    }
    return $found
}

# ---------------------------------------------------------------- sentinela (opcional)
function Get-CanaryState([string]$path) {
    try {
        $shell = New-Object -ComObject Shell.Application
        $item = $shell.Namespace((Split-Path $path)).ParseName((Split-Path $path -Leaf))
        return $item.ExtendedProperty('System.StorageProviderState')
    } catch { return $null }
}

# ---------------------------------------------------------------- reinício
function Restart-OneDrive([string]$motivo) {
    if ($Cfg.ModoSimulacao) {
        Write-GLog 'REINICIARIA ONEDRIVE' "$motivo (modo simulação: nada foi feito)"
        return $true
    }
    $procs = @(Get-OneDriveProcess)
    if ($procs.Count -gt 0) {
        Start-Process -FilePath $OdExe -ArgumentList '/shutdown' -WindowStyle Hidden
        $deadline = (Get-Date).AddSeconds($Cfg.SegundosParaFecharOneDrive)
        while (@(Get-OneDriveProcess).Count -gt 0 -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 2 }
        if (@(Get-OneDriveProcess).Count -gt 0) {
            if ($Cfg.ForcarFechamentoSeNaoFechar) {
                Get-OneDriveProcess | Stop-Process -Force
                Start-Sleep -Seconds 3
                Write-GLog 'FECHOU ONEDRIVE (FORÇADO)' "não fechou em $($Cfg.SegundosParaFecharOneDrive)s com /shutdown"
            } else {
                Write-GLog 'REINÍCIO CANCELADO' "OneDrive não fechou em $($Cfg.SegundosParaFecharOneDrive)s com /shutdown; não forcei o fechamento"
                return $false
            }
        }
    }
    Start-Sleep -Seconds 3
    Start-Process -FilePath $OdExe -ArgumentList '/background' -WindowStyle Hidden
    $deadline = (Get-Date).AddSeconds(45)
    while (@(Get-OneDriveProcess).Count -eq 0 -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 2 }
    $ok = @(Get-OneDriveProcess).Count -gt 0
    Write-GLog 'REINICIOU ONEDRIVE' ("{0}. Reaberto: {1}" -f $motivo, $(if ($ok) { 'sim' } else { 'NÃO - verificar' }))
    return $ok
}

# ================================================================ modo diagnóstico
if ($Diagnostico) {
    $out = New-Object System.Collections.Generic.List[string]
    function P([string]$s) { $out.Add($s); Write-Host $s }
    P "=== OneDrive Guardian - diagnóstico $((Get-Date).ToString('MM/dd/yyyy hh:mm tt', $Inv)) ==="
    P "Windows: $([Environment]::OSVersion.VersionString)  PowerShell: $($PSVersionTable.PSVersion)"
    $procs = @(Get-OneDriveProcess)
    P "OneDrive rodando: $($procs.Count -gt 0)  $(if ($procs) { 'PID ' + ($procs.Id -join ',') + ' CPU total ' + [int]($procs | Measure-Object CPU -Sum).Sum + 's' })"
    try { P "Versão OneDrive: $((Get-Item $OdExe).VersionInfo.ProductVersion)" } catch { P "OneDrive.exe não encontrado em $OdExe" }
    $root = Get-OneDriveFolder
    P "Pasta OneDrive: $root"
    P ""
    P "--- SyncDiagnostics.log (gravado pelo OneDrive) ---"
    $d = Read-SyncDiagnostics
    if ($d) { $d.PSObject.Properties | ForEach-Object { P ("  {0,-17} {1}" -f $_.Name, $_.Value) } } else { P "  (arquivo não encontrado)" }
    P ""
    P "--- Office ---"
    $uns = @(Get-OfficeUnsaved)
    P ("  Documentos não salvos agora: {0}" -f $(if ($uns.Count) { $uns -join '; ' } else { 'nenhum' }))
    $ofc = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\OfficeFileCache'
    if (Test-Path $ofc) {
        $fc = Get-ChildItem $ofc -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object Length -Sum
        P ("  Cache de upload do Office: {0} arquivos, {1:N0} MB" -f $fc.Count, ($fc.Sum / 1MB))
    }
    foreach ($k in 'HKCU:\Software\Microsoft\Office\16.0\Common\Internet', 'HKCU:\Software\Microsoft\Office\16.0\Word\Options') {
        $v = Get-ItemProperty $k -ErrorAction SilentlyContinue
        if ($v) {
            $v.PSObject.Properties | Where-Object { $_.Name -match 'AutoSave|AutoRecover|UseOnlineContent|OfficeFileCache|FileCache' } |
                ForEach-Object { P ("  {0}\{1} = {2}" -f (Split-Path $k -Leaf), $_.Name, $_.Value) }
        }
    }
    P ""
    if ($root -and (Test-Path $root)) {
        P "--- Pasta OneDrive (pode levar alguns minutos) ---"
        $top = Get-ChildItem $root -Directory -Force -ErrorAction SilentlyContinue
        $rows = foreach ($t in $top) {
            $n = 0; try { foreach ($x in [IO.Directory]::EnumerateFileSystemEntries($t.FullName, '*', [IO.SearchOption]::AllDirectories)) { $n++ } } catch { $n = -1 }
            [pscustomobject]@{ Pasta = $t.Name; Itens = $n }
        }
        $rows | Sort-Object Itens -Descending | Select-Object -First 15 | ForEach-Object { P ("  {0,10}  {1}" -f $_.Itens, $_.Pasta) }
        P ""
        P "  Pastas de desenvolvimento dentro do OneDrive (deixam a varredura muito lenta):"
        $dev = Get-ChildItem $root -Recurse -Directory -Force -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -in 'node_modules', '.git', '.venv', 'venv', '__pycache__', '.next', 'bin', 'obj', '.gradle', 'target' } |
            Select-Object -First 40
        if ($dev) { $dev | ForEach-Object { P "    $($_.FullName)" } } else { P "    nenhuma" }
        P ""
        P "  Cópias de conflito (OneDrive cria 'nome-$env:COMPUTERNAME.ext' quando duas versões colidem):"
        $conf = Get-ChildItem $root -Recurse -File -Force -Filter "*-$env:COMPUTERNAME*" -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending | Select-Object -First 30
        if ($conf) { $conf | ForEach-Object { P ("    {0}  {1}" -f $_.LastWriteTime.ToString('MM/dd/yyyy hh:mm tt', $Inv), $_.FullName) } } else { P "    nenhuma" }
        P ""
        P "  Office: arquivos temporários de bloqueio (~$*) esquecidos:"
        Get-ChildItem $root -Recurse -File -Force -Filter '~$*' -ErrorAction SilentlyContinue | Select-Object -First 20 |
            ForEach-Object { P ("    {0}  {1}" -f $_.LastWriteTime.ToString('MM/dd/yyyy hh:mm tt', $Inv), $_.FullName) }
        P ""
        P "  Sentinela: estado de um arquivo recém-sincronizado e de um antigo (para calibrar):"
        $sample = Get-ChildItem $root -File -Force -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 3
        foreach ($s in $sample) { P ("    StorageProviderState={0}  attrs={1}  {2}" -f (Get-CanaryState $s.FullName), $s.Attributes, $s.Name) }
    }
    $dfile = Join-Path $ScriptDir ("Diagnostico-{0}.txt" -f (Get-Date -Format 'yyyyMMdd-HHmm'))
    $out | Set-Content $dfile -Encoding UTF8
    Write-Host "`nRelatório salvo em $dfile"
    exit 0
}

# ================================================================ verificação normal
$state = Get-State
$now = Get-Date
$procs = @(Get-OneDriveProcess)

# 1) OneDrive fechado?
if ($procs.Count -eq 0) {
    $state.StuckSince = $null
    if ($Cfg.IniciarSeOneDriveFechado) {
        if ($Cfg.ModoSimulacao) { Write-GLog 'ABRIRIA ONEDRIVE' 'OneDrive não estava rodando (modo simulação: nada foi feito)' }
        else {
            Start-Process -FilePath $OdExe -ArgumentList '/background' -WindowStyle Hidden
            Write-GLog 'ABRIU ONEDRIVE' 'OneDrive não estava rodando; aberto em segundo plano'
        }
    }
    Save-State $state; exit 0
}

# 2) Arquivo sentinela: a prova direta de que o OneDrive está enviando arquivos.
#    Um arquivo minúsculo em OneDrive\.onedrive-guardian\ é reescrito a cada 15 min,
#    depois de sincronizado. Se não sincronizar em MinutosTravadoAntesDeAgir, está travado.
#    (Calibrado neste PC: System.StorageProviderState = 2 em arquivos sincronizados.)
$why = @()
$canaryMin = 0
if ($Cfg.UsarArquivoSentinela -and @($Cfg.ValoresSentinelaSincronizado).Count -gt 0) {
    $root = Get-OneDriveFolder
    if ($root -and (Test-Path $root)) {
        $cdir = Join-Path $root '.onedrive-guardian'
        $cfile = Join-Path $cdir 'sentinela.txt'
        if (-not (Test-Path $cdir)) { New-Item -ItemType Directory $cdir | Out-Null }
        $cw = To-Date $state.CanaryWritten
        $cs = if (Test-Path $cfile) { Get-CanaryState $cfile } else { $null }
        $synced = ($null -ne $cs) -and (@($Cfg.ValoresSentinelaSincronizado) -contains [int]$cs)
        if ($null -eq $cw -or -not (Test-Path $cfile)) {
            Set-Content $cfile ("verificado " + (Iso $now)) -Encoding ASCII
            $state.CanaryWritten = Iso $now
        } elseif ($synced) {
            if (($now - $cw).TotalMinutes -ge 15) {
                Set-Content $cfile ("verificado " + (Iso $now)) -Encoding ASCII
                $state.CanaryWritten = Iso $now
            }
        } elseif ($null -ne $cs) {
            $canaryMin = [int]($now - $cw).TotalMinutes
            $why += "arquivo sentinela sem subir para a nuvem há $canaryMin min (estado=$cs)"
        }
    }
}

# 3) Relatório do próprio OneDrive (SyncDiagnostics.log). Só vale se for recente e do
#    processo atual: neste PC ele pode ficar dezenas de minutos sem ser reescrito.
$d = Read-SyncDiagnostics
$prev = $state.Last
$cpuNow = [double]($procs | Measure-Object CPU -Sum).Sum
$fresh = $d -and ($procs.Id -contains $d.Pid) -and (($now - $d.Gerado).TotalMinutes -le $Cfg.MinutosRelatorioValido)
$reportStuck = $false; $progress = $false
if ($fresh) {
    $pending = ($d.FilesToUpload -gt 0) -or ($d.ChangesToSend -gt 0)
    if ($d.SyncStall -ne 0 -or $d.ScanStall -ne 0) { $reportStuck = $true; $why += 'o próprio OneDrive detectou travamento' }
    if ($pending) {
        $reportStuck = $true; $why += "$($d.FilesToUpload) arquivo(s) / $($d.ChangesToSend) alteração(ões) esperando envio"
        if ($prev -and [int64]$prev.Pid -eq $d.Pid) {
            if ($d.BytesUploaded -gt [int64]$prev.BytesUploaded -or $d.Uploads -gt [int64]$prev.Uploads -or
                $d.FilesToUpload -lt [int64]$prev.FilesToUpload -or $d.ChangesToSend -lt [int64]$prev.ChangesToSend) { $progress = $true }
        }
    }
    if ($d.ScanState -ne 0) { $why += "varredura ativa (scanState=$($d.ScanState))" }
    $state.Last = @{ Pid = $d.Pid; BytesUploaded = $d.BytesUploaded; Uploads = $d.Uploads; FilesToUpload = $d.FilesToUpload
                     ChangesToSend = $d.ChangesToSend; ScanState = $d.ScanState; Cpu = $cpuNow; At = Iso $now }
}
if (-not $fresh -or -not $reportStuck -or $progress) { $state.StuckSince = $null }
elseif (-not $state.StuckSince) { $state.StuckSince = Iso $now }
$reportMin = if ($state.StuckSince) { [int]($now - (To-Date $state.StuckSince)).TotalMinutes } else { 0 }

# Aviso (no máximo a cada 6 h) se o OneDrive parou de atualizar o próprio relatório
if ($d) {
    $ageH = ($now - $d.Gerado).TotalHours
    $runH = ($now - ($procs | Sort-Object StartTime | Select-Object -First 1).StartTime).TotalHours
    if ($ageH -ge 3 -and $runH -ge 3) {
        $sw = To-Date $state.LastStaleWarn
        if (-not $sw -or ($now - $sw).TotalHours -ge 6) {
            Write-GLog 'AVISO' ("O OneDrive não atualiza o relatório de diagnóstico há {0:N1} h" -f $ageH)
            $state.LastStaleWarn = Iso $now
        }
    }
}

# 4) Atividade de envio: quanto o OneDrive leu do disco desde a última verificação.
#    Para enviar um arquivo ele precisa lê-lo; um backup grande em andamento aparece aqui.
#    Enquanto houver leitura forte, o tempo "travado" não corre.
$ioNow = 0
foreach ($pp in $procs) {
    try { $ioNow += [int64](Get-CimInstance Win32_Process -Filter "ProcessId=$($pp.Id)").ReadTransferCount } catch { }
}
$pidKey = (($procs.Id | Sort-Object) -join ',')
$ioMB = $null
if ($state.Io -and "$($state.Io.Pids)" -eq $pidKey) {
    $prevAt = To-Date $state.Io.At
    $mins = [Math]::Max(1, ($now - $prevAt).TotalMinutes)
    $ioMB = ($ioNow - [int64]$state.Io.Bytes) / 1MB
    if ($ioMB -ge ($Cfg.MBLidosPor5MinIndicaEnvio * $mins / 5)) { $state.LastUploadActivity = Iso $now }
}
$state.Io = @{ Pids = $pidKey; Bytes = $ioNow; At = Iso $now }
$lua = To-Date $state.LastUploadActivity
if ($lua) {
    $sinceActivity = [int]($now - $lua).TotalMinutes
    if ($canaryMin -gt $sinceActivity) { $canaryMin = $sinceActivity }
    if ($reportMin -gt $sinceActivity) { $reportMin = $sinceActivity }
}
if ($null -ne $ioMB) { $why += ("OneDrive leu {0:N0} MB desde a última verificação" -f $ioMB) }

$stuckMin = [Math]::Max($canaryMin, $reportMin)
$busy = $stuckMin -gt 0

if ($Cfg.RegistrarCadaVerificacao) {
    Write-GLog 'VERIFICAÇÃO' ("travado há {0} min (sentinela {1}, relatório {2}). CPU OneDrive {3:N0}s. {4}" -f $stuckMin, $canaryMin, $reportMin, $cpuNow, ($why -join '; '))
}

# 5) Decide
if ($stuckMin -lt $Cfg.MinutosTravadoAntesDeAgir) { Save-State $state; exit 0 }

$restarts = @($state.LastRestarts | ForEach-Object { To-Date $_ } | Where-Object { $_ -and ($now - $_).TotalHours -lt 24 })
$lastRestart = $restarts | Sort-Object | Select-Object -Last 1
if ($lastRestart -and ($now - $lastRestart).TotalMinutes -lt $Cfg.MinutosEsperaAposReinicio) { Save-State $state; exit 0 }
if ($restarts.Count -ge $Cfg.MaxReiniciosPor24h) {
    $lw = To-Date $state.LastLimitWarn
    if (-not $lw -or ($now - $lw).TotalHours -ge 6) {
        Write-GLog 'LIMITE ATINGIDO' ("OneDrive continua travado ({0}) mas já foi reiniciado {1}x em 24h. Não vou reiniciar de novo; precisa de verificação manual." -f ($why -join '; '), $restarts.Count)
        $state.LastLimitWarn = Iso $now
    }
    Save-State $state; exit 0
}

# 6) Checagens de segurança (adiamentos vão para o log no máximo a cada 30 min)
function Write-Deferral([string]$texto) {
    $dw = To-Date $state.LastDeferWarn
    if (-not $dw -or ($now - $dw).TotalMinutes -ge 30) { Write-GLog 'REINÍCIO ADIADO' $texto; $state.LastDeferWarn = Iso $now }
}
$motivo = "travado há $stuckMin min sem progresso: " + ($why -join '; ')
if ($fresh -and $d.Hydrations -gt 0) {
    Write-Deferral "$motivo. Motivo do adiamento: $($d.Hydrations) download(s) em andamento"
    Save-State $state; exit 0
}
if ($Cfg.AdiarSeOfficeComAlteracoesNaoSalvas) {
    $uns = @(Get-OfficeUnsaved)
    if ($uns.Count -gt 0) {
        Write-Deferral "$motivo. Motivo do adiamento: documento(s) do Office com alterações não salvas: $($uns -join '; ')"
        Save-State $state; exit 0
    }
}
if ($Cfg.AdiarSeArquivoModificadoNosUltimosSegundos -gt 0) {
    $recent = @(Get-RecentlyModified (Get-OneDriveFolder) $Cfg.AdiarSeArquivoModificadoNosUltimosSegundos)
    if ($recent.Count -gt 0) {
        Write-Deferral "$motivo. Motivo do adiamento: arquivo(s) sendo gravados agora: $($recent -join '; ')"
        Save-State $state; exit 0
    }
}

# 7) Age
$ok = Restart-OneDrive $motivo
# Conta também na simulação, para que espera e limite se comportem como no modo real.
$state.LastRestarts = @($restarts | ForEach-Object { Iso $_ }) + @(Iso $now)
$state.StuckSince = $null
$state.Last = $null
Save-State $state
