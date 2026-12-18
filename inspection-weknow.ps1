#Requires -Version 3.0
# Compatível com Windows PowerShell 3.0/4.0 (Server 2012/2012 R2) e 5.1 (Server 2016+),
# para que o relatório possa ser gerado também em servidores fora dos requisitos.
<#
.SYNOPSIS
  Verifica se o servidor atende aos requisitos mínimos do Weknow (servidor back-end)
  e gera relatório em HTML (opcionalmente também TXT e JSON, com -GerarTxtJson).

.DESCRIPTION
  Requisitos verificados (manual Weknow 5.2 - Weknow Server / back-end):
    Hardware (mínimo)
      - Processador: 2 núcleos com frequência mínima de 2,0 GHz.
      - Memória RAM: 8 GB.
      - Armazenamento: SSD NVMe PCIe Gen4 (ou superior), gravação >= 2.000 MB/s e leitura >= 3.000 MB/s.
      - Espaço livre: 100 GB exclusivos para o Weknow.
    Hardware (recomendações)
      - Processador Intel Xeon ou equivalente.
      - Em VM, evitar CPU emulada.
      - Servidor exclusivo para o Weknow.
      - Weknow em um segundo disco (D:, E:...); no C: é aceito, principalmente em clientes antigos.
    Software
      - Windows Server 2016, 2019 ou 2022 (atualizações do Windows não são verificadas pelo script).
      - Microsoft Visual C++ 2010 Redistributable Package.
      - PostgreSQL 15.14, em instância exclusiva (instalador do Weknow ou técnico autorizado).
      - Metadados offline: DuckDB (padrão, embutido) ou MonetDB (compatibilidade).
      - TLS 1.2 habilitado (integração com o Telegram).

  Unidade avaliada:
    - Com -Unidade, é usada a unidade informada.
    - Sem -Unidade, o script detecta a unidade onde o Weknow está instalado (serviços e
      programas instalados). Se não estiver instalado, usa o primeiro disco fixo que não é
      o do sistema (ex.: D:) ou, na falta dele, o C:.

  Teste de velocidade de disco:
    - Se o diskspd.exe (Microsoft) estiver na pasta do script ou no PATH, ele é usado.
    - Caso contrário, é usado um teste nativo com a mesma configuração: 1 arquivo, blocos de 1 MiB,
      fila de 8 operações, sem cache do Windows.
    - São feitas várias rodadas com pausas; vale a mediana. Se oscilar muito, o item fica em Atenção.
    - Resultados em MB/s decimais (1 MB = 1.000.000 bytes), a unidade usada pelos fabricantes de SSD.

.PARAMETER Unidade
  Letra da unidade onde o Weknow está/será instalado. Padrão: detecção automática.
.PARAMETER PastaSaida
  Pasta onde os relatórios serão gravados. Padrão: a pasta do próprio script
  (se não houver permissão de gravação, a Área de Trabalho).
.PARAMETER TamanhoTesteGB
  Limite total de dados gravados pelo teste de disco (padrão 2 GB).
  1/4 vai para o arquivo de teste e o restante é dividido entre as rodadas de gravação.
  O arquivo é apagado no final. Com o DiskSpd o limite não se aplica: cada rodada grava por 1 segundo.
.PARAMETER RodadasTeste
  Quantidade de rodadas do teste de disco (padrão 5). O resultado é a mediana.
.PARAMETER SemTesteDisco
  Não executa o teste de velocidade de disco.
.PARAMETER SemTesteRede
  Não testa a conexão TLS 1.2 com api.telegram.org.
.PARAMETER GerarTxtJson
  Além do HTML, gera também o relatório em TXT (texto puro) e JSON (para integração).
.PARAMETER NaoAbrir
  Não abre o relatório HTML ao final.

.EXAMPLE
  # PowerShell como Administrador, no servidor:
  Set-ExecutionPolicy -Scope Process Bypass -Force
  .\inspection-weknow.ps1              # detecta a unidade do Weknow automaticamente
  .\inspection-weknow.ps1 -Unidade D   # força a unidade D:
#>
[CmdletBinding()]
param(
    [string]$Unidade,
    [string]$PastaSaida,
    [ValidateRange(1, 64)][int]$TamanhoTesteGB = 2,
    [ValidateRange(1, 20)][int]$RodadasTeste = 5,
    [switch]$SemTesteDisco,
    [switch]$SemTesteRede,
    [switch]$NaoAbrir,
    [switch]$GerarTxtJson
)

$ErrorActionPreference = 'SilentlyContinue'
$ProgressPreference    = 'SilentlyContinue'
$versaoScript          = '3.1'
$versaoManual          = '5.2'
$inicio                = Get-Date
$stamp                 = Get-Date -Format 'yyyyMMdd_HHmmss'

function Test-PastaGravavel([string]$Pasta) {
    if (-not $Pasta) { return $false }
    try {
        if (-not (Test-Path $Pasta)) { New-Item -ItemType Directory -Path $Pasta -Force -ErrorAction Stop | Out-Null }
        $tmp = Join-Path $Pasta ".teste_gravacao_$stamp.tmp"
        [IO.File]::WriteAllText($tmp, 'x'); Remove-Item $tmp -Force -ErrorAction SilentlyContinue
        $true
    } catch { $false }
}
# Relatórios na pasta do script; sem permissão de gravação (ex.: Program Files sem Administrador) -> Área de Trabalho
$pastaScript = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
if (-not $PastaSaida) { $PastaSaida = $pastaScript }
if (-not (Test-PastaGravavel $PastaSaida)) {
    $alternativa = [Environment]::GetFolderPath('Desktop')
    if (-not (Test-PastaGravavel $alternativa)) { $alternativa = $env:TEMP }
    Write-Warning "Sem permissão de gravação em '$PastaSaida'. Os relatórios serão gravados em '$alternativa'."
    $PastaSaida = $alternativa
}
$saida = Join-Path $PastaSaida "Relatorio_Weknow_${env:COMPUTERNAME}_$stamp"

# =====================================================================================
#  Estruturas e funções auxiliares
# =====================================================================================
$checks = New-Object System.Collections.ArrayList
$secoes = [ordered]@{}
$avisos = New-Object System.Collections.ArrayList

function Add-Check {
    param(
        [string]$Categoria, [string]$Item, [string]$Requisito, [string]$Encontrado,
        [ValidateSet('OK', 'ATENCAO', 'FALHA', 'INFO')][string]$Status, [string]$Observacao = ''
    )
    [void]$checks.Add([pscustomobject]@{
        Categoria = $Categoria; Item = $Item; Requisito = $Requisito
        Encontrado = $Encontrado; Status = $Status; Observacao = $Observacao
    })
}
function Add-Secao([string]$Titulo, $Conteudo) {
    $txt = ($Conteudo | Out-String -Width 250).TrimEnd()
    if (-not $txt) { $txt = '(sem dados)' }
    $secoes[$Titulo] = $txt
}
function Write-Etapa([string]$t) { Write-Host "  > $t" -ForegroundColor Cyan }
function Format-GB($bytes) { '{0:N1} GB' -f ($bytes / 1GB) }
function Get-ExePath([string]$PathName) {
    if (-not $PathName) { return $null }
    if ($PathName -match '^\s*"([^"]+)"') { return $Matches[1] }
    if ($PathName -match '^\s*(.+?\.exe)\b') { return $Matches[1] }
    $null
}

Write-Host ''
Write-Host "Weknow $versaoManual - verificação de requisitos do servidor (script v$versaoScript)" -ForegroundColor Green
Write-Host "Servidor: $env:COMPUTERNAME" -ForegroundColor Green
Write-Host ''

$ehAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $ehAdmin) {
    $msg = 'O script não foi executado como Administrador: algumas informações (saúde do SSD, recursos do Windows) podem ficar incompletas.'
    [void]$avisos.Add($msg)
    Write-Warning $msg
}

# =====================================================================================
#  Coleta base
# =====================================================================================
Write-Etapa 'Coletando informações do sistema'
$cs    = Get-CimInstance Win32_ComputerSystem
$os    = Get-CimInstance Win32_OperatingSystem
$bios  = Get-CimInstance Win32_BIOS
$cpu   = @(Get-CimInstance Win32_Processor)
$procs = @{}
Get-Process | ForEach-Object { $procs[[int]$_.Id] = $_.ProcessName }
$listen = @(Get-NetTCPConnection -State Listen | Sort-Object LocalPort -Unique |
    Select-Object LocalAddress, LocalPort, OwningProcess, @{ n = 'Processo'; e = { $procs[[int]$_.OwningProcess] } })
$servicos = @(Get-CimInstance Win32_Service)
$regsUninstall = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
                 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
$apps = @(Get-ItemProperty $regsUninstall | Where-Object DisplayName |
    Select-Object DisplayName, DisplayVersion, Publisher, InstallDate,
        @{ n = 'Arquitetura'; e = { if ($_.PSPath -match 'WOW6432Node') { 'x86' } else { 'x64' } } },
        @{ n = 'InstallLocation'; e = { "$($_.InstallLocation)".Trim().Trim('"').TrimEnd('\') } } |
    Sort-Object DisplayName, InstallLocation -Unique)

$regexVM = 'Virtual|VMware|KVM|QEMU|HVM|Xen|VirtualBox|Standard PC|OpenStack|Bochs|Nutanix|AHV|Google Compute|Amazon EC2|Parallels'
$ehVM = ($cs.Model -match $regexVM) -or ($cs.Manufacturer -match 'VMware|QEMU|Xen|innotek|Red Hat|Nutanix|Amazon|Google|Parallels') -or
        ($cs.Manufacturer -match 'Microsoft Corporation' -and $cs.Model -match 'Virtual')
$ambiente = if ($ehVM) { "Virtualizado ($($cs.Manufacturer) / $($cs.Model))" } else { "Físico ($($cs.Manufacturer) / $($cs.Model))" }
$ips = (Get-NetIPAddress -AddressFamily IPv4 |
    Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254*' }).IPAddress -join ', '

Add-Secao 'Identificação do servidor' ([pscustomobject]@{
    Hostname        = $env:COMPUTERNAME
    Dominio         = $cs.Domain
    Fabricante      = $cs.Manufacturer
    Modelo          = $cs.Model
    NumeroSerie     = $bios.SerialNumber
    BIOS            = "$($bios.SMBIOSBIOSVersion) ($($bios.Manufacturer))"
    Ambiente        = $ambiente
    IPs             = $ips
    UltimoBoot      = $os.LastBootUpTime
    DataColeta      = $inicio.ToString('dd/MM/yyyy HH:mm:ss')
    UsuarioExecucao = "$env:USERDOMAIN\$env:USERNAME"
    Administrador   = $ehAdmin
} | Format-List)

# =====================================================================================
#  INSTALAÇÃO WEKNOW - localização e unidade avaliada
# =====================================================================================
Write-Etapa 'Localizando a instalação do Weknow'
$catInst  = 'Instalação Weknow'
$sysDrive = "$env:SystemDrive".TrimEnd(':').ToUpper()
$regexComp = '(?i)\\(Server|TaskManager|Task Manager|Apache|MonetDB|DuckDB|Client|Cliente)(\\.*)?$'

$compWeknow = New-Object System.Collections.ArrayList
foreach ($s in $servicos) {
    $exe = Get-ExePath $s.PathName
    if (-not $exe -or $exe -match 'pg_ctl\.exe$') { continue }
    if ($exe -match '(?i)\\wknw_[^\\]+\.exe$' -or $exe -match '(?i)\\weknow\\' -or "$($s.Name) $($s.DisplayName)" -match '(?i)weknow') {
        $pastaExe = Split-Path $exe -Parent
        $instancia = if ($pastaExe -match $regexComp) { $pastaExe -replace $regexComp, '' } else { Split-Path $pastaExe -Parent }
        $instancia = $instancia -replace '(?i)\\Apache\\bin$', ''
        $instancia = $instancia.Substring(0, 1).ToUpper() + $instancia.Substring(1)
        [void]$compWeknow.Add([pscustomobject]@{
            Origem = 'Serviço'; Componente = $s.DisplayName; Estado = "$($s.State)"
            Versao = (Get-Item $exe).VersionInfo.ProductVersion; Instancia = $instancia; Caminho = $exe
            Unidade = $exe.Substring(0, 1).ToUpper()
        })
    }
}
foreach ($a in ($apps | Where-Object { $_.DisplayName -match '(?i)weknow' -and $_.InstallLocation })) {
    $loc = $a.InstallLocation
    $instancia = if ($loc -match $regexComp) { $loc -replace $regexComp, '' } else { Split-Path $loc -Parent }
    $instancia = $instancia.Substring(0, 1).ToUpper() + $instancia.Substring(1)
    [void]$compWeknow.Add([pscustomobject]@{
        Origem = 'Programa instalado'; Componente = $a.DisplayName; Estado = '-'
        Versao = $a.DisplayVersion; Instancia = $instancia; Caminho = $loc; Unidade = $loc.Substring(0, 1).ToUpper()
    })
}

$instancias = @($compWeknow | Group-Object { $_.Instancia.ToLower() } | ForEach-Object {
    $g = $_.Group
    $svcs = @($g | Where-Object Origem -eq 'Serviço')
    [pscustomobject]@{
        Instancia  = ($g | Select-Object -First 1).Instancia
        Unidade    = ($g | Select-Object -First 1).Unidade
        Servicos   = $svcs.Count
        EmExecucao = @($svcs | Where-Object Estado -eq 'Running').Count
    }
} | Sort-Object EmExecucao, Servicos -Descending)

# Unidade principal: instância com mais serviços em execução
$unidadeDetectada = if ($instancias.Count) { $instancias[0].Unidade } else { $null }

if ($Unidade) {
    $Unidade = $Unidade.Trim().TrimEnd(':', '\').ToUpper()
    $origemUnidade = 'informada pelo parâmetro -Unidade'
} elseif ($unidadeDetectada) {
    $Unidade = $unidadeDetectada
    $origemUnidade = "detectada pela instalação do Weknow ($($instancias[0].Instancia))"
} else {
    $volSec = Get-Volume | Where-Object { $_.DriveType -eq 'Fixed' -and $_.DriveLetter -and "$($_.DriveLetter)".ToUpper() -ne $sysDrive -and $_.FileSystem -match 'NTFS|ReFS' } |
        Sort-Object SizeRemaining -Descending | Select-Object -First 1
    if ($volSec) {
        $Unidade = "$($volSec.DriveLetter)".ToUpper()
        $origemUnidade = 'Weknow não encontrado: presumido o disco fora do sistema com mais espaço livre'
    } else {
        $Unidade = $sysDrive
        $origemUnidade = 'Weknow não encontrado e não há outro disco: presumida a unidade do sistema'
    }
}
Write-Host "    Unidade avaliada: ${Unidade}: ($origemUnidade)" -ForegroundColor Gray

Add-Secao 'Componentes do Weknow encontrados' $(if ($compWeknow.Count) {
    ($instancias | Format-Table -AutoSize | Out-String) + ($compWeknow | Sort-Object Instancia, Origem, Componente | Format-Table Origem, Componente, Estado, Versao, Caminho -AutoSize -Wrap | Out-String -Width 250)
} else { 'Nenhuma instalação do Weknow encontrada.' })

if ($instancias.Count) {
    $txtInst = ($instancias | ForEach-Object {
        "$($_.Instancia) ($($_.EmExecucao)/$($_.Servicos) serviço(s) em execução)"
    }) -join ' | '
    Add-Check $catInst 'Instalação encontrada' '-' $txtInst 'INFO' $(if ($instancias.Count -gt 1) { "$($instancias.Count) instâncias encontradas; a principal considerada é a com mais serviços em execução." } else { '' })
} else {
    Add-Check $catInst 'Instalação encontrada' '-' 'Weknow não instalado neste servidor' 'INFO'
}
Add-Check $catInst 'Unidade avaliada' '-' "${Unidade}:" 'INFO' $origemUnidade

# Recomendação: Weknow em um segundo disco (D:, E:...)
$reqDisco2 = 'Recomendado: segundo disco (D:, E:...)'
$numSys = (Get-Partition -DriveLetter $sysDrive | Get-Disk).Number
$numWk  = (Get-Partition -DriveLetter $Unidade | Get-Disk).Number
$unidadesInst = @($instancias | Select-Object -ExpandProperty Unidade -Unique)
$obsOutras = if ($unidadesInst.Count -gt 1) { " Instâncias em mais de uma unidade: $(($unidadesInst | ForEach-Object { "${_}:" }) -join ', ')." } else { '' }
if ($Unidade -eq $sysDrive) {
    $temOutro = [bool](Get-Volume | Where-Object { $_.DriveType -eq 'Fixed' -and $_.DriveLetter -and "$($_.DriveLetter)".ToUpper() -ne $sysDrive })
    $obs = if ($instancias.Count) { 'Instalado no disco do sistema: aceito (comum em clientes antigos), mas o recomendado é um segundo disco.' }
           elseif ($temOutro) { 'Para a nova instalação, prefira o segundo disco.' }
           else { 'O servidor não possui segundo disco; o recomendado é adicionar um disco dedicado ao Weknow.' }
    Add-Check $catInst 'Disco da instalação' $reqDisco2 "${Unidade}: (disco do sistema)" 'ATENCAO' ($obs + $obsOutras)
} elseif ($null -ne $numSys -and $numSys -eq $numWk) {
    Add-Check $catInst 'Disco da instalação' $reqDisco2 "${Unidade}: (partição do mesmo disco físico do ${sysDrive}:)" 'ATENCAO' `
        ("${Unidade}: e ${sysDrive}: estão no mesmo disco: não há separação real de E/S entre o Windows e o Weknow." + $obsOutras)
} else {
    Add-Check $catInst 'Disco da instalação' $reqDisco2 "${Unidade}: (disco separado do sistema)" 'OK' $obsOutras.Trim()
}

# Metadados offline: DuckDB (padrão, embutido) ou MonetDB (compatibilidade)
$monet = @($servicos | Where-Object { $_.Name -match '(?i)monetdb' -or $_.DisplayName -match '(?i)monetdb' -or $_.PathName -match '(?i)monetdb' })
if ($monet) {
    Add-Check $catInst 'Metadados offline' 'DuckDB (padrão) ou MonetDB (compatibilidade)' `
        ('MonetDB: ' + (($monet | ForEach-Object { "$($_.DisplayName) [$($_.State)]" }) -join ', ')) 'INFO' `
        'MonetDB continua suportado por compatibilidade. O DuckDB é o padrão e não requer servidor de banco dedicado. A escolha é feita na configuração dos metadados.'
} else {
    Add-Check $catInst 'Metadados offline' 'DuckDB (padrão) ou MonetDB (compatibilidade)' 'Nenhum serviço MonetDB (DuckDB é embutido e não exige serviço)' 'INFO'
}

# =====================================================================================
#  HARDWARE - Processador
# =====================================================================================
Write-Etapa 'Processador'
$sockets  = $cpu.Count
$nucleos  = [int]($cpu | Measure-Object NumberOfCores -Sum).Sum
$logicos  = [int]($cpu | Measure-Object NumberOfLogicalProcessors -Sum).Sum
$clockMax = [int]($cpu | Measure-Object MaxClockSpeed -Minimum).Minimum
$cpuNome  = (($cpu | Select-Object -First 1).Name -replace '\s+', ' ').Trim()
$catHw    = 'Hardware'

Add-Secao 'Processador' ($cpu | Select-Object Name, Manufacturer, SocketDesignation, NumberOfCores, NumberOfLogicalProcessors,
    MaxClockSpeed, CurrentClockSpeed, L2CacheSize, L3CacheSize, VirtualizationFirmwareEnabled | Format-List)

$txtCpu = "$sockets processador(es), $nucleos núcleo(s) físico(s), $logicos lógico(s)"
if ($nucleos -ge 2) {
    Add-Check $catHw 'Processador - núcleos' '2 núcleos ou mais' $txtCpu 'OK'
} else {
    Add-Check $catHw 'Processador - núcleos' '2 núcleos ou mais' $txtCpu 'FALHA' `
        'Apenas 1 núcleo físico (com mais de um lógico). O mínimo exigido são 2 núcleos.'
}

Add-Check $catHw 'Processador - frequência' '2,0 GHz ou superior' ('{0:N2} GHz' -f ($clockMax / 1000)) `
    $(if ($clockMax -ge 2000) { 'OK' } else { 'FALHA' }) $(if ($ehVM) { 'Em VM, a frequência reportada vem do host.' } else { '' })

if ($cpuNome -match 'Xeon|EPYC') {
    Add-Check $catHw 'Processador - modelo' 'Recomendado: Intel Xeon ou equivalente' $cpuNome 'OK'
} else {
    Add-Check $catHw 'Processador - modelo' 'Recomendado: Intel Xeon ou equivalente' $cpuNome 'INFO' 'Recomendação do manual (processador de classe servidor), não é requisito mínimo.'
}

if ($ehVM) {
    $cpuEmulada = $cpuNome -match 'QEMU Virtual CPU|Common KVM|kvm64|qemu64|Common 32|Common 64'
    Add-Check $catHw 'Processador virtual' 'Recomendado: evitar CPU emulada' $cpuNome `
        $(if ($cpuEmulada) { 'ATENCAO' } else { 'OK' }) `
        $(if ($cpuEmulada) { 'CPU emulada/genérica detectada: pode reduzir significativamente o desempenho do Weknow. Consulte no hypervisor uma opção adequada (ex.: tipo "host" ou passthrough).' } else { '' })
}

# =====================================================================================
#  HARDWARE - Memória
# =====================================================================================
Write-Etapa 'Memória'
$pentes     = @(Get-CimInstance Win32_PhysicalMemory)
$ramInstGB  = [math]::Round((($pentes | Measure-Object Capacity -Sum).Sum) / 1GB, 1)
$ramVisGB   = [math]::Round($cs.TotalPhysicalMemory / 1GB, 1)
$ramLivreGB = [math]::Round($os.FreePhysicalMemory / 1MB, 1)
Add-Secao 'Memória RAM' (
    ($pentes | Select-Object BankLabel, DeviceLocator, @{ n = 'GB'; e = { [math]::Round($_.Capacity / 1GB, 1) } }, Speed, Manufacturer, PartNumber | Format-Table -AutoSize | Out-String) +
    "Instalada: $ramInstGB GB`nVisível ao Windows: $ramVisGB GB`nLivre no momento da coleta: $ramLivreGB GB")
$ramTxt = ('{0:N1} GB visíveis ao Windows' -f $ramVisGB) + $(if ($ramInstGB -gt 0 -and $ramInstGB -ne $ramVisGB) { ' ({0:N1} GB instalados)' -f $ramInstGB } else { '' })
Add-Check $catHw 'Memória RAM' '8 GB ou mais' $ramTxt $(if ($ramVisGB -ge 7.5) { 'OK' } else { 'FALHA' }) `
    'O mínimo considera apenas o Weknow no servidor; pode ser necessário mais conforme a utilização.'

# =====================================================================================
#  ARMAZENAMENTO
# =====================================================================================
Write-Etapa "Armazenamento (unidade ${Unidade}:)"
$catDisco = 'Armazenamento'
$pdAll = @(Get-PhysicalDisk)
Add-Secao 'Discos físicos' ($pdAll | Select-Object DeviceId, FriendlyName, Model, FirmwareVersion, MediaType, BusType,
    @{ n = 'TamanhoGB'; e = { [math]::Round($_.Size / 1GB, 1) } }, HealthStatus, OperationalStatus | Format-Table -AutoSize)
Add-Secao 'Volumes' (Get-Volume | Where-Object DriveLetter | Sort-Object DriveLetter | Select-Object DriveLetter, FileSystemLabel, FileSystem,
    @{ n = 'TamanhoGB'; e = { [math]::Round($_.Size / 1GB, 1) } }, @{ n = 'LivreGB'; e = { [math]::Round($_.SizeRemaining / 1GB, 1) } }, HealthStatus | Format-Table -AutoSize)

function Get-PcieInfo([int]$DiskNumber) {
    # Get-PnpDeviceProperty só existe a partir do Windows Server 2016 / Windows 10
    if (-not (Get-Command Get-PnpDeviceProperty -ErrorAction SilentlyContinue)) { return $null }
    $dd = Get-CimInstance Win32_DiskDrive | Where-Object { $_.Index -eq $DiskNumber } | Select-Object -First 1
    if (-not $dd) { return $null }
    $id = $dd.PNPDeviceID
    for ($i = 0; $i -lt 5 -and $id; $i++) {
        $id = (Get-PnpDeviceProperty -InstanceId $id -KeyName 'DEVPKEY_Device_Parent').Data
        if ($id -like 'PCI\*') {
            $p = @{}
            Get-PnpDeviceProperty -InstanceId $id | Where-Object KeyName -like 'DEVPKEY_PciDevice_*' |
                ForEach-Object { $p[($_.KeyName -replace 'DEVPKEY_PciDevice_', '')] = $_.Data }
            if ($p.ContainsKey('CurrentLinkSpeed')) {
                return [pscustomobject]@{
                    Controlador  = (Get-PnpDevice -InstanceId $id).FriendlyName
                    InstanceId   = $id
                    GenAtual     = [int]$p.CurrentLinkSpeed
                    GenMax       = [int]$p.MaxLinkSpeed
                    LanesAtual   = [int]$p.CurrentLinkWidth
                    LanesMax     = [int]$p.MaxLinkWidth
                }
            }
        }
    }
    $null
}
$gtps = @{ 1 = '2,5 GT/s'; 2 = '5 GT/s'; 3 = '8 GT/s'; 4 = '16 GT/s'; 5 = '32 GT/s'; 6 = '64 GT/s' }

$vol = Get-Volume -DriveLetter $Unidade
$pdSel = $null
if (-not $vol) {
    Add-Check $catDisco "Unidade ${Unidade}:" 'Unidade existente' 'Unidade não encontrada' 'FALHA' 'Informe a unidade correta com o parâmetro -Unidade.'
} else {
    $livreGB = [math]::Round($vol.SizeRemaining / 1GB, 1)
    Add-Check $catDisco "Espaço livre (${Unidade}:)" '100 GB livres para o Weknow' "$(Format-GB $vol.SizeRemaining) livres de $(Format-GB $vol.Size)" `
        $(if ($livreGB -ge 100) { 'OK' } else { 'FALHA' })

    $disco = Get-Partition -DriveLetter $Unidade | Get-Disk
    if ($disco) { $pdSel = $pdAll | Where-Object { $_.DeviceId -eq [string]$disco.Number } | Select-Object -First 1 }

    if (-not $pdSel) {
        Add-Check $catDisco "Tipo de disco (${Unidade}:)" 'SSD NVMe PCIe Gen4+' 'Não identificado (Storage Spaces, RAID ou disco virtual)' 'ATENCAO' `
            'Valide manualmente o tipo de armazenamento que hospeda esta unidade.'
    } else {
        $modelo = "$($pdSel.FriendlyName)".Trim()
        $sufixoVM = if ($ehVM) { ' Em VM, o disco é virtual: confirme no hypervisor/storage que o datastore está em SSD NVMe.' } else { '' }

        # Tipo de mídia
        $media = "$($pdSel.MediaType)"
        $stMedia = switch ($media) { 'SSD' { 'OK' } 'HDD' { 'FALHA' } default { 'ATENCAO' } }
        Add-Check $catDisco 'Tipo de mídia' 'SSD' "$media - $modelo" $stMedia $(if ($stMedia -ne 'OK') { "Tipo de mídia não confirmado como SSD.$sufixoVM" } else { '' })

        # Barramento
        $bus = "$($pdSel.BusType)"
        $stBus = if ($bus -eq 'NVMe') { 'OK' } elseif ($ehVM) { 'ATENCAO' } else { 'FALHA' }
        Add-Check $catDisco 'Interface' 'NVMe (PCIe)' $bus $stBus $(if ($stBus -ne 'OK') { "Disco não é NVMe.$sufixoVM" } else { '' })

        # Geração PCIe
        if ($bus -eq 'NVMe') {
            $pcie = Get-PcieInfo ([int]$disco.Number)
            if ($pcie) {
                $txtPcie = "Gen$($pcie.GenAtual) x$($pcie.LanesAtual) ($($gtps[$pcie.GenAtual])) - máx. do link: Gen$($pcie.GenMax) x$($pcie.LanesMax)"
                if ($pcie.GenAtual -ge 4) {
                    Add-Check $catDisco 'PCIe - geração do link' 'Geração 4 ou superior' $txtPcie 'OK'
                } elseif ($pcie.GenMax -ge 4) {
                    Add-Check $catDisco 'PCIe - geração do link' 'Geração 4 ou superior' $txtPcie 'ATENCAO' 'O SSD suporta Gen4+, mas o link negociado está abaixo (slot/placa-mãe/BIOS).'
                } else {
                    Add-Check $catDisco 'PCIe - geração do link' 'Geração 4 ou superior' $txtPcie 'FALHA'
                }
                Add-Secao 'Link PCIe do SSD' ($pcie | Format-List)
            } else {
                Add-Check $catDisco 'PCIe - geração do link' 'Geração 4 ou superior' 'Não identificado' 'ATENCAO' "Confira a geração PCIe no datasheet do modelo $modelo."
            }
        } else {
            Add-Check $catDisco 'PCIe - geração do link' 'Geração 4 ou superior' "Não se aplica ($bus)" $(if ($ehVM) { 'ATENCAO' } else { 'FALHA' }) $sufixoVM.Trim()
        }

        # Itens que o Windows não informa
        Add-Check $catDisco 'Modelo do disco' '-' ($modelo + $(if ("$($pdSel.FirmwareVersion)".Trim()) { " (firmware $("$($pdSel.FirmwareVersion)".Trim()))" } else { '' })) 'INFO' `
            $(if ($ehVM) { 'Disco virtual: o modelo físico e as velocidades dependem do storage do host.' } else { 'Para confirmar a especificação (geração PCIe e velocidades), consulte o datasheet do fabricante.' })

        # Saúde
        $saude = "$($pdSel.HealthStatus)"
        $rel = if (Get-Command Get-StorageReliabilityCounter -ErrorAction SilentlyContinue) { Get-StorageReliabilityCounter -PhysicalDisk $pdSel } else { $null }
        $txtSaude = $saude
        if ($rel) {
            $partes = @()
            if ($null -ne $rel.Wear) { $partes += "desgaste $($rel.Wear)%" }
            if ($rel.Temperature)    { $partes += "temperatura $($rel.Temperature) °C" }
            if ($rel.PowerOnHours)   { $partes += "$($rel.PowerOnHours) h ligado" }
            if ($partes) { $txtSaude += ' - ' + ($partes -join ', ') }
            Add-Secao 'Confiabilidade do SSD' ($rel | Select-Object Wear, Temperature, TemperatureMax, PowerOnHours, ReadErrorsTotal, WriteErrorsTotal, ReadLatencyMax, WriteLatencyMax | Format-List)
        }
        $stSaude = if ($saude -ne 'Healthy') { 'FALHA' } elseif ($rel -and $rel.Wear -ge 80) { 'ATENCAO' } else { 'OK' }
        Add-Check $catDisco 'Saúde do disco' 'Saudável' $txtSaude $stSaude
    }
}

# ----------------------------- Teste de velocidade -----------------------------------
$codigoBench = @'
using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32.SafeHandles;

// E/S sequencial em 1 arquivo, com fila de operações e sem o cache do Windows (equivale a SEQ1M Q8T1).
public static class WkSeqBench
{
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern SafeFileHandle CreateFileW(string name, uint access, uint share, IntPtr sa, uint disp, uint flags, IntPtr tmpl);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool ReadFile(SafeFileHandle h, IntPtr buf, uint n, IntPtr done, IntPtr ov);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool WriteFile(SafeFileHandle h, IntPtr buf, uint n, IntPtr done, IntPtr ov);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetOverlappedResult(SafeFileHandle h, IntPtr ov, out uint done, bool wait);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr VirtualAlloc(IntPtr addr, UIntPtr size, uint type, uint protect);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool VirtualFree(IntPtr addr, UIntPtr size, uint type);

    const uint GENERIC_READ = 0x80000000, GENERIC_WRITE = 0x40000000, SHARE_RW = 3, OPEN_EXISTING = 3;
    const uint NO_BUFFERING = 0x20000000, OVERLAPPED = 0x40000000;
    const int ERROR_IO_PENDING = 997;

    public static void Create(string file, long size)
    {
        using (FileStream fs = new FileStream(file, FileMode.Create, FileAccess.Write, FileShare.ReadWrite))
            fs.SetLength(size);
    }

    // Para ao atingir "seconds" (0 = sem limite de tempo) ou "maxBytes", o que vier primeiro. Retorna MB/s (decimal).
    public static double Run(string file, long size, int block, int qd, bool write, double seconds, long maxBytes)
    {
        IntPtr mem = VirtualAlloc(IntPtr.Zero, (UIntPtr)(ulong)((long)block * qd), 0x3000, 0x04);
        if (mem == IntPtr.Zero) throw new OutOfMemoryException();
        IntPtr[] ovs = new IntPtr[qd];
        ManualResetEvent[] evs = new ManualResetEvent[qd];
        bool[] busy = new bool[qd];
        try
        {
            for (int i = 0; i < qd; i++)
            {
                ovs[i] = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(NativeOverlapped)));
                evs[i] = new ManualResetEvent(false);
            }
            if (write)
            {
                // dados aleatórios: evita que compressão/deduplicação do storage infle o resultado
                byte[] tmp = new byte[block];
                Random rnd = new Random();
                for (int i = 0; i < qd; i++)
                {
                    rnd.NextBytes(tmp);
                    Marshal.Copy(tmp, 0, new IntPtr(mem.ToInt64() + (long)i * block), block);
                }
            }
            using (SafeFileHandle h = CreateFileW(file, write ? GENERIC_WRITE : GENERIC_READ, SHARE_RW, IntPtr.Zero,
                                                  OPEN_EXISTING, NO_BUFFERING | OVERLAPPED, IntPtr.Zero))
            {
                if (h.IsInvalid) throw new IOException("CreateFile falhou, erro " + Marshal.GetLastWin32Error());
                long offset = 0, issued = 0, total = 0;
                int slot = 0, pending = 0;
                string erro = null;
                Stopwatch sw = Stopwatch.StartNew();
                while (true)
                {
                    bool more = erro == null && issued < maxBytes && (seconds <= 0 || sw.Elapsed.TotalSeconds < seconds);
                    if (!more && pending == 0) break;
                    if (busy[slot])
                    {
                        uint n;
                        if (GetOverlappedResult(h, ovs[slot], out n, true)) total += n;
                        else erro = "Erro de E/S " + Marshal.GetLastWin32Error();
                        busy[slot] = false; pending--;
                    }
                    if (more && erro == null)
                    {
                        if (offset + block > size) offset = 0;
                        evs[slot].Reset();
                        NativeOverlapped o = new NativeOverlapped();
                        o.OffsetLow = unchecked((int)(offset & 0xFFFFFFFF));
                        o.OffsetHigh = (int)(offset >> 32);
                        o.EventHandle = evs[slot].SafeWaitHandle.DangerousGetHandle();
                        Marshal.StructureToPtr(o, ovs[slot], false);
                        IntPtr buf = new IntPtr(mem.ToInt64() + (long)slot * block);
                        bool ok = write ? WriteFile(h, buf, (uint)block, IntPtr.Zero, ovs[slot])
                                        : ReadFile(h, buf, (uint)block, IntPtr.Zero, ovs[slot]);
                        int e = ok ? 0 : Marshal.GetLastWin32Error();
                        if (!ok && e != ERROR_IO_PENDING) erro = "Erro de E/S " + e;
                        else { busy[slot] = true; pending++; offset += block; issued += block; }
                    }
                    slot = (slot + 1) % qd;
                }
                sw.Stop();
                if (erro != null) throw new IOException(erro);
                return total / 1e6 / sw.Elapsed.TotalSeconds;
            }
        }
        finally
        {
            for (int i = 0; i < qd; i++)
            {
                if (ovs[i] != IntPtr.Zero) Marshal.FreeHGlobal(ovs[i]);
                if (evs[i] != null) evs[i].Close();
            }
            VirtualFree(mem, UIntPtr.Zero, 0x8000);
        }
    }
}
'@

function Get-Estatistica($Valores) {
    $v = @($Valores | Sort-Object)
    if (-not $v.Count) { return $null }
    $meio = [int][math]::Floor($v.Count / 2)
    $med = if ($v.Count % 2) { $v[$meio] } else { ($v[$meio - 1] + $v[$meio]) / 2 }
    [pscustomobject]@{
        Mediana = [double]$med; Minimo = [double]$v[0]; Maximo = [double]$v[-1]; Rodadas = $v.Count
        OscilacaoPct = $(if ($med -gt 0) { [math]::Round(100 * ($v[-1] - $v[0]) / $med) } else { 0 })
    }
}

# Regra do resultado (a mediana é o valor de referência):
#   todas as rodadas atingem o mínimo              -> OK
#   nenhuma rodada chega à metade do mínimo        -> FALHA (conclusivo mesmo oscilando)
#   oscilação (máx - mín) acima de 30% da mediana  -> ATENCAO (inconclusivo)
#   demais casos                                   -> OK/FALHA pela mediana
function Get-StatusDisco($Est, [double]$Exigido) {
    if ($Est.Minimo -ge $Exigido) { return 'OK' }
    if ($Est.Maximo -lt ($Exigido / 2)) { return 'FALHA' }
    if ($Est.OscilacaoPct -gt 30) { return 'ATENCAO' }
    if ($Est.Mediana -ge $Exigido) { 'OK' } else { 'FALHA' }
}

function Invoke-TesteDisco {
    param([string]$Letra, [int]$TotalGB, [int]$Rodadas)
    $res = [pscustomobject]@{ Leitura = $null; Gravacao = $null; Metodo = ''; Detalhe = ''; Erro = '' }
    $pasta = "${Letra}:\WeknowTesteDisco_$stamp"
    $segLeitura = 5; $pausa = 5; $fila = 8
    try {
        New-Item -ItemType Directory -Path $pasta -Force -ErrorAction Stop | Out-Null
        $arq = Join-Path $pasta 'teste.dat'
        $arqMB = $TotalGB * 256                                                          # 1/4 do total: preenchimento do arquivo
        $gravMB = [math]::Max(1, [math]::Floor(($TotalGB * 1024 - $arqMB) / $Rodadas))   # restante: rodadas de gravação
        $tam = [long]$arqMB * 1MB
        $porRodada = [long]$gravMB * 1MB
        $config = "1 arquivo de $arqMB MiB, blocos de 1 MiB, fila de $fila, sem cache do Windows, $Rodadas rodadas com pausas"

        $diskspd = @((Join-Path $PSScriptRoot 'diskspd.exe'), (Join-Path $PSScriptRoot 'amd64\diskspd.exe'),
                     (Get-Command diskspd.exe).Source) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
        if ($diskspd) {
            $res.Metodo = "DiskSpd ($config)"
            $medir = {
                param([bool]$Grava)
                $seg = if ($Grava) { 1 } else { $segLeitura }
                $out = (& $diskspd "-c$($arqMB)M" '-b1M' '-t1' "-o$fila" '-Su' '-W0' "-d$seg" $(if ($Grava) { '-w100' } else { '-w0' }) $arq 2>&1 | Out-String)
                # linha "total:  bytes | I/Os | MiB/s | I/O per s" -> MiB/s convertido para MB/s
                if ($out -notmatch 'total:\s+\d+\s+\|\s+\d+\s+\|\s+([\d\.,]+)') { throw "Saída do DiskSpd não reconhecida: $($out.Trim())" }
                [double]($Matches[1] -replace ',', '.') * 1.048576
            }
        } else {
            $res.Metodo = "Teste nativo ($config)"
            if (-not ('WkSeqBench' -as [type])) { Add-Type -TypeDefinition $codigoBench -Language CSharp -ErrorAction Stop }
            [WkSeqBench]::Create($arq, $tam)
            [void][WkSeqBench]::Run($arq, $tam, 1MB, $fila, $true, 0, $tam)   # preenchimento inicial (não medido)
            $medir = {
                param([bool]$Grava)
                # gravação limitada por volume, para respeitar o total definido em -TamanhoTesteGB
                if ($Grava) { [WkSeqBench]::Run($arq, $tam, 1MB, $fila, $true, 10, $porRodada) }
                else        { [WkSeqBench]::Run($arq, $tam, 1MB, $fila, $false, $segLeitura, [long]::MaxValue) }
            }
        }

        # Todas as leituras antes das gravações, para uma não atrapalhar a outra
        $leituras = @(); $gravacoes = @(); $linhas = @()
        foreach ($tipo in 'Leitura', 'Gravação') {
            foreach ($i in 1..$Rodadas) {
                Start-Sleep -Seconds $pausa
                $v = [math]::Round((& $medir ($tipo -eq 'Gravação')), 0)
                if ($tipo -eq 'Leitura') { $leituras += $v } else { $gravacoes += $v }
                $linha = '{0} {1}/{2}: {3:N0} MB/s' -f $tipo, $i, $Rodadas, $v
                $linhas += $linha
                Write-Host "    $linha" -ForegroundColor Gray
            }
        }
        $res.Leitura  = Get-Estatistica $leituras
        $res.Gravacao = Get-Estatistica $gravacoes
        $fmt = '{0}: mediana {1:N0} | mínimo {2:N0} | máximo {3:N0} MB/s | oscilação {4}%'
        $res.Detalhe = (@($linhas) + '' +
            ($fmt -f 'Leitura ', $res.Leitura.Mediana, $res.Leitura.Minimo, $res.Leitura.Maximo, $res.Leitura.OscilacaoPct) +
            ($fmt -f 'Gravação', $res.Gravacao.Mediana, $res.Gravacao.Minimo, $res.Gravacao.Maximo, $res.Gravacao.OscilacaoPct)) -join "`n"
    } catch {
        $res.Erro = $_.Exception.Message
    } finally {
        Remove-Item -Path $pasta -Recurse -Force -ErrorAction SilentlyContinue
    }
    $res
}

$reqLeit = 'Leitura sequencial >= 3.000 MB/s'
$reqGrav = 'Gravação sequencial >= 2.000 MB/s'
if ($SemTesteDisco) {
    Add-Check $catDisco 'Velocidade de leitura'  $reqLeit 'Não testado (-SemTesteDisco)' 'ATENCAO'
    Add-Check $catDisco 'Velocidade de gravação' $reqGrav 'Não testado (-SemTesteDisco)' 'ATENCAO'
    Add-Secao 'Teste de velocidade de disco' 'Teste não executado (-SemTesteDisco).'
} elseif (-not $vol) {
    Add-Secao 'Teste de velocidade de disco' 'Teste não executado: unidade não encontrada.'
} elseif ($vol.SizeRemaining -lt (($TamanhoTesteGB + 2) * 1GB)) {
    Add-Check $catDisco 'Velocidade de disco' "$reqLeit; $reqGrav" "Espaço livre insuficiente para o teste de $TamanhoTesteGB GB" 'ATENCAO'
    Add-Secao 'Teste de velocidade de disco' 'Teste não executado: espaço livre insuficiente.'
} else {
    Write-Etapa "Teste de velocidade de disco em ${Unidade}: ($RodadasTeste rodadas, cerca de 2 minutos)"
    $bench = Invoke-TesteDisco -Letra $Unidade -TotalGB $TamanhoTesteGB -Rodadas $RodadasTeste
    if ($bench.Erro) {
        Add-Check $catDisco 'Velocidade de disco' "$reqLeit; $reqGrav" "Erro no teste: $($bench.Erro)" 'ATENCAO' 'Meça manualmente com DiskSpd ou CrystalDiskMark.'
    } else {
        foreach ($m in @(
            @{ Item = 'Velocidade de leitura';  Req = $reqLeit; Est = $bench.Leitura;  Exigido = 3000 },
            @{ Item = 'Velocidade de gravação'; Req = $reqGrav; Est = $bench.Gravacao; Exigido = 2000 })) {
            $e = $m.Est
            $st = Get-StatusDisco $e $m.Exigido
            $obs = if ($st -eq 'ATENCAO') { "Inconclusivo: os valores oscilaram $($e.OscilacaoPct)% entre as rodadas. Repita com o servidor ocioso ou confirme com DiskSpd/CrystalDiskMark. " } else { '' }
            if ($st -eq 'FALHA') { $obs += 'Antes de reprovar o disco só por este item, confirme com DiskSpd ou CrystalDiskMark. ' }
            if ($ehVM) { $obs += 'Em VM, este é o desempenho que chega à VM; pode ser menor que o do SSD físico do host. ' }
            Add-Check $catDisco $m.Item $m.Req ('{0:N0} MB/s (mín. {1:N0}, máx. {2:N0})' -f $e.Mediana, $e.Minimo, $e.Maximo) $st ($obs + "Mediana de $($e.Rodadas) rodadas. Método: $($bench.Metodo).")
        }
    }
    Add-Secao 'Teste de velocidade de disco' ("Método: $($bench.Metodo)`n" + $bench.Detalhe + $(if ($bench.Erro) { "`nErro: $($bench.Erro)" } else { '' }))
}

# =====================================================================================
#  SOFTWARE - Sistema operacional
# =====================================================================================
Write-Etapa 'Sistema operacional'
$catSw = 'Software'
$build = [int]$os.BuildNumber
$ehServer = $os.ProductType -ne 1
$ubr = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion').UBR
$versoesServer = @{ 14393 = 'Windows Server 2016'; 17763 = 'Windows Server 2019'; 20348 = 'Windows Server 2022' }

Add-Secao 'Sistema operacional' ([pscustomobject]@{
    Nome         = $os.Caption
    Versao       = $os.Version
    Build        = "$build.$ubr"
    Arquitetura  = $os.OSArchitecture
    InstaladoEm  = $os.InstallDate
    UltimoBoot   = $os.LastBootUpTime
    Idioma       = (Get-WinSystemLocale).Name
    FusoHorario  = [TimeZoneInfo]::Local.Id
    FuncaoDominio = @('Estação isolada', 'Estação em domínio', 'Servidor isolado', 'Servidor membro', 'Controlador de domínio (backup)', 'Controlador de domínio (primário)')[[int]$cs.DomainRole]
} | Format-List)

$txtOs = "$($os.Caption) (build $build.$ubr, $($os.OSArchitecture))"
if ($ehServer -and $versoesServer.ContainsKey($build)) {
    Add-Check $catSw 'Sistema operacional' 'Windows Server 2016 até 2022' $txtOs 'OK'
} elseif ($ehServer -and $build -gt 20348) {
    Add-Check $catSw 'Sistema operacional' 'Windows Server 2016 até 2022' $txtOs 'ATENCAO' 'Versão mais recente que a homologada pelo Weknow: confirme a homologação com a Weknow.'
} else {
    Add-Check $catSw 'Sistema operacional' 'Windows Server 2016 até 2022' $txtOs 'FALHA' $(if (-not $ehServer) { 'Não é uma edição Windows Server.' } else { 'Versão anterior ao Windows Server 2016.' })
}

# ------------------------------- Visual C++ 2010 -------------------------------------
Write-Etapa 'Visual C++ 2010 Redistributable'
$vc = @($apps | Where-Object { $_.DisplayName -match 'Visual C\+\+ 2010' })
if ($vc) {
    $archs = ($vc | ForEach-Object { if ($_.DisplayName -match 'x64') { 'x64' } elseif ($_.DisplayName -match 'x86') { 'x86' } }) | Sort-Object -Unique
    Add-Check $catSw 'Visual C++ 2010 Redistributable' 'Instalado' (($vc | ForEach-Object { "$($_.DisplayName) ($($_.DisplayVersion))" }) -join ' | ') 'OK' `
        $(if (@($archs).Count -lt 2) { "Somente a versão $($archs -join '/') está instalada." } else { '' })
} else {
    Add-Check $catSw 'Visual C++ 2010 Redistributable' 'Instalado' 'Não encontrado' 'FALHA' 'Instale o Microsoft Visual C++ 2010 Redistributable Package.'
}
Add-Secao 'Pacotes Visual C++ instalados' ($apps | Where-Object { $_.DisplayName -match 'Visual C\+\+' } | Select-Object DisplayName, DisplayVersion, Arquitetura | Format-Table -AutoSize)

# ------------------------------- TLS 1.2 ---------------------------------------------
Write-Etapa 'TLS 1.2'
$catRede = 'Rede e segurança'
function Get-TlsRole([string]$Role) {
    $k = "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\$Role"
    $p = Get-ItemProperty $k
    $en  = if ($p -and $null -ne $p.Enabled) { [int]$p.Enabled } else { $null }
    $dbd = if ($p -and $null -ne $p.DisabledByDefault) { [int]$p.DisabledByDefault } else { $null }
    $hab = -not ($en -eq 0 -or $dbd -eq 1)
    $origem = if ($null -eq $en -and $null -eq $dbd) { 'padrão do Windows' } else { "registro: Enabled=$en, DisabledByDefault=$dbd" }
    [pscustomobject]@{ Papel = $Role; Habilitado = $hab; Origem = $origem }
}
$tlsCli = Get-TlsRole 'Client'
$tlsSrv = Get-TlsRole 'Server'
$txtTls = "Cliente: $(if ($tlsCli.Habilitado) { 'habilitado' } else { 'DESABILITADO' }) ($($tlsCli.Origem)); Servidor: $(if ($tlsSrv.Habilitado) { 'habilitado' } else { 'DESABILITADO' }) ($($tlsSrv.Origem))"
Add-Check $catRede 'TLS 1.2 (SChannel)' 'TLS 1.2 habilitado (Telegram)' $txtTls `
    $(if ($tlsCli.Habilitado -and $tlsSrv.Habilitado) { 'OK' } else { 'FALHA' }) `
    $(if (-not ($tlsCli.Habilitado -and $tlsSrv.Habilitado)) { 'Habilite o TLS 1.2 em HKLM\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2 (Enabled=1, DisabledByDefault=0) e reinicie.' } else { '' })

# WinHTTP: DefaultSecureProtocols (0x800 = TLS 1.2). Sem valor = padrão do SO (TLS 1.2 incluso a partir do 2016).
$whttp = @()
foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\WinHttp',
               'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Internet Settings\WinHttp') {
    $v = (Get-ItemProperty $k).DefaultSecureProtocols
    $whttp += [pscustomobject]@{ Chave = $k -replace 'HKLM:\\', 'HKLM\'; DefaultSecureProtocols = $(if ($null -ne $v) { '0x{0:X}' -f $v } else { '(padrão do SO)' }); TLS12 = $(if ($null -eq $v) { $true } else { [bool]($v -band 0x800) }) }
}
$netCrypto = @()
foreach ($k in 'HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v4.0.30319') {
    $p = Get-ItemProperty $k
    $netCrypto += [pscustomobject]@{ Chave = $k -replace 'HKLM:\\', 'HKLM\'; SchUseStrongCrypto = $p.SchUseStrongCrypto; SystemDefaultTlsVersions = $p.SystemDefaultTlsVersions }
}
if ($whttp | Where-Object { -not $_.TLS12 }) {
    Add-Check $catRede 'TLS 1.2 (WinHTTP)' 'TLS 1.2 incluído em DefaultSecureProtocols' (($whttp | ForEach-Object { "$($_.Chave): $($_.DefaultSecureProtocols)" }) -join '; ') 'ATENCAO' `
        'DefaultSecureProtocols foi configurado sem o bit do TLS 1.2 (0x800).'
}
Add-Secao 'Configuração TLS' (($tlsCli, $tlsSrv | Format-Table -AutoSize | Out-String) + "WinHTTP:`n" + ($whttp | Format-Table -AutoSize | Out-String) + ".NET Framework:`n" + ($netCrypto | Format-Table -AutoSize | Out-String))

if (-not $SemTesteRede) {
    Write-Etapa 'Testando conexão TLS 1.2 com api.telegram.org'
    $tcp = $null; $ssl = $null
    try {
        $tcp = New-Object System.Net.Sockets.TcpClient
        $ar = $tcp.BeginConnect('api.telegram.org', 443, $null, $null)
        if (-not $ar.AsyncWaitHandle.WaitOne(10000)) { throw 'tempo esgotado ao conectar na porta 443' }
        $tcp.EndConnect($ar)
        $ssl = New-Object System.Net.Security.SslStream($tcp.GetStream(), $false)
        $ssl.ReadTimeout = 10000; $ssl.WriteTimeout = 10000
        $ssl.AuthenticateAsClient('api.telegram.org', $null, [System.Security.Authentication.SslProtocols]::Tls12, $false)
        Add-Check $catRede 'Conexão com o Telegram' 'Handshake TLS 1.2 com api.telegram.org:443' "Conectado: $($ssl.SslProtocol), $($ssl.CipherAlgorithm) $($ssl.CipherStrength) bits" 'OK'
    } catch {
        $erro = $_.Exception.Message
        if ($_.Exception.InnerException) { $erro += " ($($_.Exception.InnerException.Message))" }
        Add-Check $catRede 'Conexão com o Telegram' 'Handshake TLS 1.2 com api.telegram.org:443' "Falhou: $erro" 'ATENCAO' `
            'Necessário apenas se o Telegram for utilizado. Verifique TLS 1.2, firewall, proxy e DNS.'
    } finally {
        if ($ssl) { $ssl.Dispose() }
        if ($tcp) { $tcp.Close() }
    }
}

# =====================================================================================
#  PostgreSQL
# =====================================================================================
Write-Etapa 'PostgreSQL'
$catPg = 'PostgreSQL'
$svcPg = @($servicos | Where-Object { $_.Name -match 'postgres' -or $_.DisplayName -match 'postgres' -or $_.PathName -match 'pg_ctl\.exe' })
$instPg = New-Object System.Collections.ArrayList
foreach ($s in $svcPg) {
    $ver = $null; $dataDir = $null; $porta = $null
    if ($s.PathName -match '"?([^"]*?)\\pg_ctl\.exe') {
        $exe = Join-Path $Matches[1] 'postgres.exe'
        if (Test-Path $exe) { $ver = ((& $exe --version 2>&1 | Out-String).Trim() -replace '^.*?\)\s*', '') }
    }
    if ($s.PathName -match '-D\s+"([^"]+)"' -or $s.PathName -match '-D\s+(\S+)') { $dataDir = $Matches[1] }
    if ($dataDir) {
        $conf = Join-Path $dataDir 'postgresql.conf'
        if (Test-Path $conf) {
            $linha = Select-String -Path $conf -Pattern '^\s*port\s*=\s*(\d+)' | Select-Object -Last 1
            if ($linha) { $porta = [int]$linha.Matches[0].Groups[1].Value } else { $porta = 5432 }
        }
    }
    [void]$instPg.Add([pscustomobject]@{
        Servico = $s.Name; Estado = $s.State; Inicio = $s.StartMode; Conta = $s.StartName
        Versao = $ver; Porta = $porta; DataDir = $dataDir; Caminho = $s.PathName
    })
}
$regPg = @(Get-ChildItem 'HKLM:\SOFTWARE\PostgreSQL\Installations' | ForEach-Object { Get-ItemProperty $_.PSPath })
foreach ($r in $regPg) {
    if (-not ($instPg | Where-Object { $_.Servico -eq $r.'Service ID' })) {
        [void]$instPg.Add([pscustomobject]@{ Servico = $r.'Service ID'; Estado = '-'; Inicio = '-'; Conta = '-'; Versao = $r.Version; Porta = $null; DataDir = $r.'Data Directory'; Caminho = $r.'Base Directory' })
    }
}
if (-not $instPg.Count) {
    $pgApp = $apps | Where-Object { $_.DisplayName -match 'PostgreSQL' } | Select-Object -First 1
    if ($pgApp) { [void]$instPg.Add([pscustomobject]@{ Servico = '(sem serviço)'; Estado = '-'; Inicio = '-'; Conta = '-'; Versao = $pgApp.DisplayVersion; Porta = $null; DataDir = $null; Caminho = $pgApp.DisplayName }) }
}
Add-Secao 'PostgreSQL' $(if ($instPg.Count) { $instPg | Format-List } else { 'Nenhuma instalação do PostgreSQL encontrada.' })

$reqPg = 'PostgreSQL 15.14, instância exclusiva para o Weknow'
if (-not $instPg.Count) {
    $p5432 = $listen | Where-Object LocalPort -eq 5432 | Select-Object -First 1
    Add-Check $catPg 'PostgreSQL' $reqPg 'Não instalado' 'INFO' `
        ('Recomendado instalar pelo instalador do Weknow ou por um técnico autorizado.' + $(if ($p5432) { " Atenção: a porta 5432 já está em uso pelo processo $($p5432.Processo)." } else { '' }))
} else {
    $txtPg = ($instPg | ForEach-Object { "$($_.Servico): $(if ($_.Versao) { $_.Versao } else { 'versão desconhecida' })$(if ($_.Porta) { " (porta $($_.Porta))" })" }) -join ' | '
    $okVersao = @($instPg | Where-Object { $_.Versao -match '^15\.14\b' })
    if ($okVersao.Count -and $instPg.Count -eq 1) {
        Add-Check $catPg 'PostgreSQL' $reqPg $txtPg 'OK'
    } elseif ($okVersao.Count) {
        Add-Check $catPg 'PostgreSQL' $reqPg $txtPg 'ATENCAO' 'Há mais de uma instalação do PostgreSQL: recomenda-se instância exclusiva para o Weknow.'
    } else {
        Add-Check $catPg 'PostgreSQL' $reqPg $txtPg 'FALHA' `
            'Versão diferente da 15.14. Em instância existente ou compartilhada, a responsabilidade pela configuração, desempenho e manutenção passa a ser do cliente.'
    }
}

# =====================================================================================
#  AMBIENTE - Servidor exclusivo
# =====================================================================================
Write-Etapa 'Exclusividade do servidor (serviços, funções e portas)'
$catAmb = 'Ambiente'
$regexPermitidos = 'postgres|pg_ctl|weknow|wknw_|monetdb'
$regexInfra = 'VMware|QEMU|qemu-ga|virtio|Hyper-V|XenTools|Citrix Hypervisor|Nutanix|Proxmox|spice|VirtualBox|Amazon|Google|Azure|' +
              'Defender|Sophos|Kaspersky|ESET|Trend Micro|Symantec|Broadcom|McAfee|Trellix|CrowdStrike|SentinelOne|Bitdefender|Avast|AVG|Fortinet|Panda|WithSecure|F-Secure|Malwarebytes|Cylance|Webroot'

# Aplicações de servidor que disputam CPU, memória e disco com o Weknow (descaracterizam o servidor exclusivo).
# Utilitários e agentes genéricos (PDF, compactadores, inventário, monitoramento, acesso remoto, backup,
# impressoras, atualizadores...) NÃO descaracterizam: apenas são listados nos dados coletados.
$regexConcorrentes = 'SQL ?Server|MSSQL|SQLAgent|sqlservr|MySQL|mysqld|MariaDB|Oracle(Service|.*Database|.*TNS)|Firebird|fbserver|fbguard|InterBase|' +
                     'MongoDB|mongod|Redis|Elasticsearch|Cassandra|CouchDB|Tomcat|nginx|httpd|Apache|JBoss|WildFly|GlassFish|Jetty|IIS Express|' +
                     'Exchange|SharePoint|Docker|containerd|Protheus|TOTVS|appserver\.exe|\bSAP\b|Sankhya|Datasul|RM\.Host|Dynamics|' +
                     'RabbitMQ|Kafka|Zookeeper|Reporting Services|Analysis Services|Power BI Report Server|Pentaho|Qlik|Tableau|Metabase|' +
                     'Jenkins|GitLab|TeamCity|Hyper-V Virtual Machine Management'

$svcTerc = foreach ($s in ($servicos | Where-Object State -eq 'Running')) {
    $exe = Get-ExePath $s.PathName
    if (-not $exe -or $exe -match '\\Windows\\') { continue }
    $empresa = (Get-Item $exe).VersionInfo.CompanyName
    $texto = "$($s.Name) $($s.DisplayName) $empresa $exe"
    if ($empresa -match '^Microsoft' -and $texto -notmatch $regexConcorrentes) { continue }
    $tipo = if ("$($s.Name) $($s.DisplayName) $exe" -match $regexPermitidos) { 'Weknow / PostgreSQL' }
            elseif ($texto -match $regexInfra) { 'Infraestrutura (virtualização/antivírus)' }
            elseif ($texto -match $regexConcorrentes) { 'Aplicação de servidor concorrente' }
            else { 'Utilitário/agente genérico' }
    [pscustomobject]@{ Servico = $s.Name; Nome = $s.DisplayName; Empresa = $empresa; Tipo = $tipo; Executavel = $exe }
}
$svcTerc = @($svcTerc)
Add-Secao 'Serviços de terceiros em execução' ($svcTerc | Sort-Object Tipo, Nome | Format-Table Tipo, Servico, Nome, Empresa, Executavel -AutoSize -Wrap)
$concorrentes = @($svcTerc | Where-Object Tipo -eq 'Aplicação de servidor concorrente')
$genericos    = @($svcTerc | Where-Object Tipo -eq 'Utilitário/agente genérico')
if ($concorrentes.Count) {
    Add-Check $catAmb 'Servidor exclusivo' 'Sem outras aplicações de servidor (bancos, web, ERP...)' `
        ("$($concorrentes.Count) aplicação(ões): " + (($concorrentes | Select-Object -First 6 | ForEach-Object { $_.Nome }) -join ', ') + $(if ($concorrentes.Count -gt 6) { ', ...' } else { '' })) `
        'ATENCAO' 'Recomendação do manual: servidor exclusivo para o Weknow, sem compartilhar recursos com outras aplicações.'
} else {
    Add-Check $catAmb 'Servidor exclusivo' 'Sem outras aplicações de servidor (bancos, web, ERP...)' `
        'Nenhuma aplicação de servidor concorrente encontrada' 'OK' `
        $(if ($genericos.Count) { "$($genericos.Count) utilitário(s)/agente(s) genérico(s) em execução (ex.: $((($genericos | Select-Object -First 3 | ForEach-Object { $_.Nome }) -join ', '))): não descaracterizam o servidor exclusivo. Lista completa nos dados coletados." } else { '' })
}

if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
    $features = @(Get-WindowsFeature | Where-Object Installed)
    Add-Secao 'Funções e recursos do Windows instalados' ($features | Select-Object DisplayName, Name, FeatureType | Format-Table -AutoSize)
    $rolesPadrao = 'FileAndStorage-Services|File-Services|Storage-Services'
    $roles = @($features | Where-Object { $_.FeatureType -eq 'Role' -and $_.Name -notmatch "^($rolesPadrao)$" })
    Add-Check $catAmb 'Funções do Windows Server' 'Sem funções adicionais (AD, IIS, DNS, DHCP, RDS...)' `
        $(if ($roles.Count) { ($roles.DisplayName -join ', ') } else { 'Apenas funções padrão' }) `
        $(if ($roles.Count) { 'ATENCAO' } else { 'OK' }) $(if ($roles.Count) { 'Funções adicionais indicam uso compartilhado do servidor.' } else { '' })
}

if ([int]$cs.DomainRole -ge 4) {
    Add-Check $catAmb 'Controlador de domínio' 'Não ser controlador de domínio' 'O servidor é um controlador de domínio' 'ATENCAO' 'Não é recomendado instalar o Weknow em um controlador de domínio.'
}

# Portas usadas pelo Apache do Weknow e PostgreSQL
$conflitos = @($listen | Where-Object { $_.LocalPort -in 80, 443 -and $_.Processo -notmatch 'httpd|apache|weknow' })
if ($conflitos) {
    Add-Check $catAmb 'Portas 80/443' 'Livres para o Apache do Weknow' (($conflitos | ForEach-Object { "$($_.LocalPort) ($($_.Processo))" }) -join ', ') 'ATENCAO' `
        'Outra aplicação (ex.: IIS) ocupa porta web padrão; o Apache pode precisar de outra porta.'
}



# Plano de energia (recomendação)
$plano = (powercfg /getactivescheme 2>$null | Out-String).Trim()
if ($plano) {
    $altoDesemp = $plano -match '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c|e9a42b02-d5df-448d-aa00-03f14749eb61'
    $nomePlano = if ($plano -match '\(([^)]+)\)\s*\*?\s*$') { $Matches[1].Trim() } else { $plano -replace '^.*?:\s*', '' }
    Add-Check $catAmb 'Plano de energia' 'Recomendado: Alto desempenho' $nomePlano $(if ($altoDesemp) { 'OK' } else { 'ATENCAO' }) `
        $(if (-not $altoDesemp) { 'Boa prática (não consta no manual): planos como "Equilibrado" reduzem a frequência do processador. Altere para "Alto desempenho" em Opções de Energia (powercfg /setactive SCHEME_MIN).' } else { '' })
}

Add-Secao 'Portas TCP em escuta' ($listen | Select-Object LocalAddress, LocalPort, Processo | Format-Table -AutoSize)
Add-Secao 'Top 15 processos por memória' (Get-Process | Sort-Object WorkingSet64 -Descending | Select-Object -First 15 ProcessName, Id,
    @{ n = 'MemoriaMB'; e = { [math]::Round($_.WorkingSet64 / 1MB, 1) } }, @{ n = 'CPU(s)'; e = { [math]::Round($_.CPU, 1) } } | Format-Table -AutoSize)
Add-Secao 'Adaptadores de rede' (Get-NetAdapter | Select-Object Name, InterfaceDescription, Status, LinkSpeed, MacAddress | Format-Table -AutoSize)
Add-Secao 'Antivírus e firewall' (
    (Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntiVirusProduct | Select-Object displayName | Out-String) +
    (Get-NetFirewallProfile | Select-Object Name, Enabled | Format-Table -AutoSize | Out-String) +
    $(if (Get-Command Get-MpComputerStatus -ErrorAction SilentlyContinue) {
        Get-MpComputerStatus | Select-Object AMServiceEnabled, RealTimeProtectionEnabled, AntivirusSignatureLastUpdated | Format-List | Out-String
    } else { '' }))
Add-Secao 'Programas instalados' ($apps | Format-Table DisplayName, DisplayVersion, Publisher, Arquitetura -AutoSize -Wrap)

# =====================================================================================
#  Resultado
# =====================================================================================
$qtd = @{
    OK      = @($checks | Where-Object Status -eq 'OK').Count
    ATENCAO = @($checks | Where-Object Status -eq 'ATENCAO').Count
    FALHA   = @($checks | Where-Object Status -eq 'FALHA').Count
    INFO    = @($checks | Where-Object Status -eq 'INFO').Count
}
if ($qtd.FALHA -gt 0) {
    $veredito = 'NAO CONFORME'; $vereditoTxt = 'Não conforme'; $vereditoCls = 'fail'
    $vereditoDesc = "$($qtd.FALHA) requisito(s) mínimo(s) não atendido(s). Corrija os itens marcados como Falha antes da instalação."
} elseif ($qtd.ATENCAO -gt 0) {
    $veredito = 'CONFORME COM RESSALVAS'; $vereditoTxt = 'Conforme com ressalvas'; $vereditoCls = 'warn'
    $vereditoDesc = "Nenhuma falha encontrada, mas $($qtd.ATENCAO) item(ns) precisam de validação manual."
} else {
    $veredito = 'CONFORME'; $vereditoTxt = 'Conforme'; $vereditoCls = 'ok'
    $vereditoDesc = 'Todos os requisitos mínimos verificados foram atendidos.'
}
$duracao = [int]((Get-Date) - $inicio).TotalSeconds

$resumoServidor = [ordered]@{
    'Servidor'            = $env:COMPUTERNAME
    'Instalação Weknow'   = $(if ($instancias.Count) { ($instancias | ForEach-Object { $_.Instancia }) -join ' | ' } else { 'Não instalado' })
    'Ambiente'            = $ambiente
    'Sistema operacional' = $txtOs
    'Processador'         = "$cpuNome ($nucleos núcleos / $logicos lógicos)"
    'Memória'             = "$ramVisGB GB"
    "Unidade avaliada (${Unidade}:)" = $(if ($pdSel) { "$($pdSel.FriendlyName) - $($pdSel.BusType) / $($pdSel.MediaType)" } elseif ($vol) { 'Disco não identificado' } else { 'Não encontrada' })
    'IPs'                 = $ips
    'Coleta'              = "$($inicio.ToString('dd/MM/yyyy HH:mm')) - $duracao s - $env:USERDOMAIN\$env:USERNAME"
}

$arquivosGerados = @("$saida.html")
if ($GerarTxtJson) {
$arquivosGerados += "$saida.txt", "$saida.json"
# ---------------------------------- TXT ----------------------------------------------
$txt = New-Object System.Text.StringBuilder
[void]$txt.AppendLine("WEKNOW $versaoManual - VERIFICAÇÃO DE REQUISITOS DO SERVIDOR  |  $env:COMPUTERNAME  |  $($inicio.ToString('dd/MM/yyyy HH:mm'))")
[void]$txt.AppendLine(('=' * 110))
[void]$txt.AppendLine("RESULTADO: $veredito  (OK: $($qtd.OK)  Atenção: $($qtd.ATENCAO)  Falha: $($qtd.FALHA)  Info: $($qtd.INFO))")
[void]$txt.AppendLine($vereditoDesc)
foreach ($a in $avisos) { [void]$txt.AppendLine("AVISO: $a") }
[void]$txt.AppendLine('')
foreach ($k in $resumoServidor.Keys) { [void]$txt.AppendLine(('{0,-22}{1}' -f "${k}:", $resumoServidor[$k])) }
[void]$txt.AppendLine('')
[void]$txt.AppendLine('CONFORMIDADE COM OS REQUISITOS')
[void]$txt.AppendLine(($checks | Format-Table Categoria, Item, Requisito, Encontrado, Status, Observacao -AutoSize -Wrap | Out-String -Width 300))
foreach ($k in $secoes.Keys) {
    [void]$txt.AppendLine(('-' * 110)); [void]$txt.AppendLine($k.ToUpper()); [void]$txt.AppendLine(('-' * 110))
    [void]$txt.AppendLine($secoes[$k]); [void]$txt.AppendLine('')
}
[IO.File]::WriteAllText("$saida.txt", $txt.ToString(), (New-Object System.Text.UTF8Encoding($true)))

# ---------------------------------- JSON ---------------------------------------------
[pscustomobject]@{
    Servidor = $env:COMPUTERNAME; DataColeta = $inicio.ToString('s'); VersaoScript = $versaoScript
    Unidade = $Unidade; Resultado = $veredito; Contagem = $qtd; Resumo = $resumoServidor
    Avisos = @($avisos); Verificacoes = @($checks); Dados = $secoes
} | ConvertTo-Json -Depth 5 | ForEach-Object { [IO.File]::WriteAllText("$saida.json", $_, (New-Object System.Text.UTF8Encoding($false))) }
}  # fim -GerarTxtJson

# ---------------------------------- HTML ---------------------------------------------
# Compatível com Internet Explorer 11 (navegador padrão do Windows Server 2016/2019): sem variáveis CSS, sem grid, JS ES5.
function Enc($s) { [System.Net.WebUtility]::HtmlEncode([string]$s) }
$rotulo = @{ OK = 'OK'; ATENCAO = 'Atenção'; FALHA = 'Falha'; INFO = 'Info' }

$css = @'
*{box-sizing:border-box}
body{margin:0;font:14px/1.5 "Segoe UI",Arial,sans-serif;color:#1f2328;background:#f3f5f8}
header{background:#0d2b4e;color:#fff;padding:22px 32px}
header h1{margin:0;font-size:21px;font-weight:600}
header p{margin:4px 0 0;color:#b9c7d8;font-size:13px}
.wrap{max-width:1240px;margin:0 auto;padding:22px 32px}
.verdict{border-radius:8px;padding:16px 20px;margin-bottom:18px;border:1px solid;border-left-width:6px;background:#fff}
.verdict b{font-size:19px;display:block}
.verdict.ok{border-color:#1a7f37;color:#1a7f37}.verdict.warn{border-color:#bf8700;color:#7d5a00}.verdict.fail{border-color:#cf222e;color:#a40e26}
.verdict span{color:#1f2328}
.avisos{background:#fff8c5;border:1px solid #d4a72c;border-radius:8px;padding:10px 16px;margin-bottom:18px;color:#7d4e00}
.cards{display:flex;flex-wrap:wrap;margin:0 -6px 18px}
.card{-ms-flex:1 1 150px;flex:1 1 150px;margin:6px;background:#fff;border:1px solid #d0d7de;border-radius:8px;padding:12px 16px;border-top:4px solid #d0d7de;cursor:pointer}
.card .n{font-size:28px;font-weight:700;line-height:1.2}.card .l{color:#57606a;font-size:12px;text-transform:uppercase;letter-spacing:.04em}
.card.OK{border-top-color:#1a7f37}.card.OK .n{color:#1a7f37}
.card.ATENCAO{border-top-color:#bf8700}.card.ATENCAO .n{color:#9a6700}
.card.FALHA{border-top-color:#cf222e}.card.FALHA .n{color:#cf222e}
.card.INFO{border-top-color:#0969da}.card.INFO .n{color:#0969da}
.card.sel{box-shadow:0 0 0 2px #0d2b4e}
.info{display:flex;flex-wrap:wrap;background:#fff;border:1px solid #d0d7de;border-radius:8px;padding:10px 14px;margin-bottom:8px}
.info div{-ms-flex:1 1 270px;flex:1 1 270px;padding:6px 8px}
.info span{display:block;color:#57606a;font-size:11px;text-transform:uppercase;letter-spacing:.04em}
h2{font-size:17px;margin:26px 0 10px;color:#0d2b4e}
.hint{color:#57606a;font-size:12px;font-weight:400;margin-left:8px}
table{width:100%;border-collapse:collapse;background:#fff;border:1px solid #d0d7de}
th{background:#eef1f4;text-align:left;font-weight:600;font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:#57606a}
th,td{padding:9px 12px;border-bottom:1px solid #e1e5ea;vertical-align:top}
tr.cat td{background:#f6f8fa;font-weight:600;color:#0d2b4e;font-size:13px;border-top:1px solid #d0d7de}
td.item{font-weight:600;width:19%}td.req{width:21%;color:#424a53}td.st{width:90px}
td.obs{color:#57606a;font-size:12.5px;width:26%}
tr.FALHA td.item{border-left:4px solid #cf222e}tr.ATENCAO td.item{border-left:4px solid #bf8700}
tr.OK td.item{border-left:4px solid #1a7f37}tr.INFO td.item{border-left:4px solid #0969da}
.pill{display:inline-block;padding:2px 10px;border-radius:12px;font-size:12px;font-weight:600;white-space:nowrap}
.pill.OK{background:#dafbe1;color:#116329}.pill.ATENCAO{background:#fff8c5;color:#7d4e00}
.pill.FALHA{background:#ffebe9;color:#a40e26}.pill.INFO{background:#ddf4ff;color:#0550ae}
.sec{background:#fff;border:1px solid #d0d7de;border-radius:8px;margin-bottom:8px}
.sec h3{margin:0;padding:10px 16px;font-size:14px;cursor:pointer;color:#0d2b4e}
.sec h3:before{content:"+ ";color:#57606a;font-family:Consolas,monospace}
.sec.open h3:before{content:"- "}
.sec pre{display:none;margin:0;padding:12px 16px;border-top:1px solid #d0d7de;font:12px/1.45 Consolas,"Courier New",monospace;overflow:auto;white-space:pre;background:#fbfcfd}
.sec.open pre{display:block}
.tools{margin:0 0 8px}.tools a{color:#0969da;cursor:pointer;margin-right:14px;font-size:13px}
footer{color:#57606a;font-size:12px;text-align:center;padding:26px}
@media print{body{background:#fff}header{background:#fff;color:#000;border-bottom:2px solid #000}header p{color:#333}
.card{cursor:default}.tools,.hint{display:none}.sec pre{display:block}.sec{page-break-inside:avoid}tr{page-break-inside:avoid}}
'@

$js = @'
(function(){
  var cards=document.querySelectorAll('.card'), filtro=null;
  function aplicar(){
    var grupos=document.querySelectorAll('#tbl tbody');
    for(var g=0;g<grupos.length;g++){
      var linhas=grupos[g].querySelectorAll('tr.chk'), vis=0;
      for(var i=0;i<linhas.length;i++){
        var mostra=!filtro||linhas[i].getAttribute('data-s')===filtro;
        linhas[i].style.display=mostra?'':'none'; if(mostra)vis++;
      }
      grupos[g].querySelector('tr.cat').style.display=vis?'':'none';
    }
    for(var c=0;c<cards.length;c++){
      var s=cards[c].getAttribute('data-s');
      cards[c].className=cards[c].className.replace(' sel','')+(s===filtro?' sel':'');
    }
  }
  for(var c=0;c<cards.length;c++){
    cards[c].onclick=function(){var s=this.getAttribute('data-s');filtro=(filtro===s)?null:s;aplicar();};
  }
  var secs=document.querySelectorAll('.sec h3');
  for(var i=0;i<secs.length;i++){secs[i].onclick=function(){var p=this.parentNode;p.className=p.className.indexOf('open')>=0?'sec':'sec open';};}
  function todas(abrir){var s=document.querySelectorAll('.sec');for(var i=0;i<s.length;i++){s[i].className=abrir?'sec open':'sec';}}
  document.getElementById('abrir').onclick=function(){todas(true);};
  document.getElementById('fechar').onclick=function(){todas(false);};
})();
'@

$h = New-Object System.Text.StringBuilder
[void]$h.AppendLine('<!DOCTYPE html>')
[void]$h.AppendLine('<!-- saved from url=(0014)about:internet -->')
[void]$h.AppendLine('<html lang="pt-BR"><head><meta charset="utf-8"><meta http-equiv="X-UA-Compatible" content="IE=edge">')
[void]$h.AppendLine('<meta name="viewport" content="width=device-width,initial-scale=1">')
[void]$h.AppendLine("<title>Weknow - Requisitos - $(Enc $env:COMPUTERNAME)</title><style>$css</style></head><body>")
[void]$h.AppendLine("<header><h1>Verificação de requisitos do servidor Weknow $versaoManual</h1><p>Weknow Server / back-end (serviços do Windows, Apache e gerenciador de tarefas) &middot; $(Enc $env:COMPUTERNAME) &middot; $(Enc $inicio.ToString('dd/MM/yyyy HH:mm'))</p></header>")
[void]$h.AppendLine('<div class="wrap">')
[void]$h.AppendLine("<div class=`"verdict $vereditoCls`"><b>$(Enc $vereditoTxt)</b><span>$(Enc $vereditoDesc)</span></div>")
if ($avisos.Count) { [void]$h.AppendLine('<div class="avisos">' + (($avisos | ForEach-Object { Enc $_ }) -join '<br>') + '</div>') }

[void]$h.AppendLine('<div class="cards">')
foreach ($s in 'OK', 'ATENCAO', 'FALHA', 'INFO') {
    [void]$h.AppendLine("<div class=`"card $s`" data-s=`"$s`" title=`"Clique para filtrar`"><div class=`"n`">$($qtd[$s])</div><div class=`"l`">$($rotulo[$s])</div></div>")
}
[void]$h.AppendLine('</div>')

[void]$h.AppendLine('<div class="info">')
foreach ($k in $resumoServidor.Keys) { [void]$h.AppendLine("<div><span>$(Enc $k)</span>$(Enc $resumoServidor[$k])</div>") }
[void]$h.AppendLine('</div>')

[void]$h.AppendLine('<h2>Conformidade com os requisitos<span class="hint">clique nos totais acima para filtrar</span></h2>')
[void]$h.AppendLine('<table id="tbl"><thead><tr><th>Item</th><th>Requisito (manual)</th><th>Encontrado</th><th>Status</th><th>Observação</th></tr></thead>')
foreach ($grp in ($checks | Group-Object Categoria)) {
    [void]$h.AppendLine("<tbody><tr class=`"cat`"><td colspan=`"5`">$(Enc $grp.Name)</td></tr>")
    foreach ($c in $grp.Group) {
        [void]$h.AppendLine("<tr class=`"chk $($c.Status)`" data-s=`"$($c.Status)`"><td class=`"item`">$(Enc $c.Item)</td><td class=`"req`">$(Enc $c.Requisito)</td><td>$(Enc $c.Encontrado)</td><td class=`"st`"><span class=`"pill $($c.Status)`">$($rotulo[$c.Status])</span></td><td class=`"obs`">$(Enc $c.Observacao)</td></tr>")
    }
    [void]$h.AppendLine('</tbody>')
}
[void]$h.AppendLine('</table>')

[void]$h.AppendLine('<h2>Dados coletados</h2><div class="tools"><a id="abrir">Expandir tudo</a><a id="fechar">Recolher tudo</a></div>')
foreach ($k in $secoes.Keys) {
    [void]$h.AppendLine("<div class=`"sec`"><h3>$(Enc $k)</h3><pre>$(Enc $secoes[$k])</pre></div>")
}
[void]$h.AppendLine("<footer>Gerado por inspection-weknow.ps1 v$versaoScript (requisitos do manual Weknow $versaoManual) em $duracao s &middot; Os requisitos consideram um ambiente dedicado ao Weknow; conforme o volume de dados, usuários simultâneos e outras aplicações, pode ser necessário ampliar os recursos.</footer>")
[void]$h.AppendLine("</div><script>$js</script></body></html>")
[IO.File]::WriteAllText("$saida.html", $h.ToString(), (New-Object System.Text.UTF8Encoding($true)))

# ---------------------------------- Console ------------------------------------------
$cores = @{ OK = 'Green'; ATENCAO = 'Yellow'; FALHA = 'Red'; INFO = 'Cyan' }
Write-Host ''
# Cada linha cabe na largura da janela (evita quebra no meio das palavras); o texto completo fica no HTML.
function Limit-Texto([string]$s, [int]$max) {
    if ($max -lt 4) { return '' }
    if ($s.Length -le $max) { return $s }
    $s.Substring(0, $max - 3) + '...'
}
$largura = 120
try { $w = $Host.UI.RawUI.WindowSize.Width; if ($w -ge 40) { $largura = $w } } catch { }
$colItem = 30
$colEnc  = $largura - 10 - 1 - $colItem - 1 - 1
Write-Host ('{0,-10} {1,-30} {2}' -f 'STATUS', 'ITEM', 'ENCONTRADO') -ForegroundColor White
foreach ($c in $checks) {
    Write-Host ('{0,-10} {1,-30} {2}' -f $rotulo[$c.Status], (Limit-Texto $c.Item $colItem), (Limit-Texto $c.Encontrado $colEnc)) -ForegroundColor $cores[$c.Status]
}
Write-Host '(texto completo e observações no relatório HTML)' -ForegroundColor DarkGray
Write-Host ''
$corVer = @{ ok = 'Green'; warn = 'Yellow'; fail = 'Red' }[$vereditoCls]
Write-Host "RESULTADO: $veredito  (OK: $($qtd.OK)  Atenção: $($qtd.ATENCAO)  Falha: $($qtd.FALHA)  Info: $($qtd.INFO))" -ForegroundColor $corVer
Write-Host "Relatório gerado:`n  $($arquivosGerados -join "`n  ")" -ForegroundColor Green

if (-not $NaoAbrir) { Invoke-Item "$saida.html" }
