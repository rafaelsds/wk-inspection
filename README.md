# wk-inspection

Verifica se um servidor Windows atende aos requisitos do **Weknow 5.2** (Weknow Server / back-end) e gera um relatório em HTML.

O script só lê informações do servidor. Ele não instala nada nem altera configurações. O teste de disco cria um arquivo temporário e o apaga no final.

## 1. Baixar no servidor

Escolha uma das opções. Nas duas, os arquivos ficam em `C:\inspection`.

### Opção A: pelo navegador

1. No servidor, abra <https://github.com/rafaelsds/wk-inspection>.
2. Clique em **Code** > **Download ZIP**.
3. Extraia o ZIP e copie o conteúdo da pasta `wk-inspection-main` para `C:\inspection`.

Se o servidor não tiver internet, baixe o ZIP em outro computador e copie a pasta para o servidor.

### Opção B: pelo PowerShell

Abra o PowerShell **como Administrador** e cole o bloco abaixo. Ele também serve para atualizar uma cópia já existente.

```powershell
$destino = 'C:\inspection'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$tmp = Join-Path $env:TEMP ('wk-inspection_' + [Guid]::NewGuid())
New-Item -ItemType Directory -Path $tmp, $destino -Force | Out-Null
Invoke-WebRequest 'https://github.com/rafaelsds/wk-inspection/archive/refs/heads/main.zip' -OutFile "$tmp\main.zip" -UseBasicParsing
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::ExtractToDirectory("$tmp\main.zip", "$tmp\zip")
Copy-Item "$tmp\zip\wk-inspection-main\*" $destino -Recurse -Force
Get-ChildItem $destino
```

## 2. Executar

Na pasta `C:\inspection`, clique com o botão direito em **`executar-inspection.bat`** e escolha **Executar como administrador**.

Mantenha o `.bat` e o `inspection-weknow.ps1` na mesma pasta.

Para usar parâmetros, abra o PowerShell como Administrador:

```powershell
C:\inspection\executar-inspection.bat -Unidade D -SemTesteRede
```

A execução leva cerca de 2 minutos. Prefira rodar fora do horário de pico, porque o teste de velocidade usa o disco intensamente.

## 3. Ver o relatório

O relatório abre sozinho no final e fica salvo na mesma pasta, com o nome `Relatorio_Weknow_<SERVIDOR>_<data>.html`.

| Status | Significado |
|---|---|
| **OK** | Atende ao requisito |
| **Atenção** | Recomendação não atendida ou item que precisa de conferência manual |
| **Falha** | Requisito mínimo não atendido |
| **Info** | Apenas informativo |

> **Atenção:** o relatório contém dados do servidor, como nome, domínio, IPs e programas instalados. Não o publique neste repositório. O `.gitignore` já bloqueia esses arquivos.

## O que é verificado

| Item | Requisito |
|---|---|
| Processador | 2 núcleos, 2,0 GHz ou superior |
| Memória | 8 GB |
| Disco | SSD NVMe PCIe Gen4 ou superior, leitura de 3.000 MB/s e gravação de 2.000 MB/s |
| Espaço livre | 100 GB |
| Sistema operacional | Windows Server 2016, 2019 ou 2022 |
| Runtime | Microsoft Visual C++ 2010 Redistributable |
| Banco de dados | PostgreSQL 15.14 |
| Telegram | TLS 1.2 habilitado e conexão com `api.telegram.org` |

Também confere recomendações, como Weknow em um segundo disco, servidor exclusivo, CPU não emulada em máquinas virtuais e plano de energia.

As atualizações do Windows **não** são verificadas: confira manualmente.

## Parâmetros

| Parâmetro | Função |
|---|---|
| `-Unidade D` | Avalia a unidade informada. Sem ele, o script detecta onde o Weknow está instalado |
| `-PastaSaida <pasta>` | Pasta onde o relatório é salvo |
| `-SemTesteDisco` | Pula o teste de velocidade de disco |
| `-SemTesteRede` | Pula o teste de conexão com o Telegram |
| `-TamanhoTesteGB 4` | Limite de dados gravados no teste de disco (padrão: 2 GB) |
| `-RodadasTeste 3` | Quantidade de rodadas do teste de disco (padrão: 5) |
| `-GerarTxtJson` | Gera também o relatório em TXT e JSON |
| `-NaoAbrir` | Não abre o relatório ao terminar |

## Sobre o teste de velocidade de disco

- O resultado é a mediana das rodadas. Em máquinas virtuais, ele mostra o desempenho que chega à VM, não o do SSD físico do host.
- Antes de reprovar um disco só por esse item, confirme com o [DiskSpd](https://github.com/microsoft/diskspd) ou o CrystalDiskMark.
- Se o `diskspd.exe` estiver na mesma pasta, o script o utiliza. Nesse caso, o limite de `-TamanhoTesteGB` não se aplica.

## Compatibilidade

Requer Windows PowerShell 3.0 ou superior. O script também roda em versões antigas, como o Windows Server 2012 R2, e aponta no relatório que elas não atendem à 5.2.
