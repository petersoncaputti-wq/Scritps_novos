@echo off
setlocal
rem ==========================================================================
rem  Copiar pasta local para o ProjectWise - versao portatil (arquivo unico)
rem
rem  Copie SOMENTE este .bat para o outro computador e de duplo clique.
rem  Requisitos no computador: ProjectWise Explorer e modulo PWPS_DAB.
rem  Os logs sao gravados na pasta Logs\CopiaParaPW ao lado deste arquivo.
rem
rem  Parametros opcionais podem ser passados ao .bat, por exemplo:
rem    "19.1 - Copiar Pasta para ProjectWise (Portatil).bat" -Simular
rem    "19.1 - Copiar Pasta para ProjectWise (Portatil).bat" -RetomarDe "Logs\CopiaParaPW\Resultado_....csv"
rem
rem  Copia SOMENTE os arquivos (inclusive de subpastas) para a pasta escolhida,
rem  sem recriar a estrutura, renomeando nomes repetidos: "arquivo (1).pdf".
rem
rem  Este arquivo e gerado a partir de
rem  "19 - Copiar Pasta Local para ProjectWise.ps1". Nao edite o codigo abaixo
rem  do marcador; altere o .ps1 e gere o .bat novamente.
rem ==========================================================================

set "CPPW_BAT=%~f0"
set "CPPW_LOG=%~dp0Logs\CopiaParaPW"
set "CPPW_PS1=%TEMP%\CopiarPastaParaPW_%RANDOM%%RANDOM%.ps1"

rem Extrai o script PowerShell embutido no final deste arquivo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$m = [char]58 + [char]58 + 'INICIO_PS1' + [char]58 + [char]58; $t = [IO.File]::ReadAllText($env:CPPW_BAT); $i = $t.LastIndexOf([char]10 + $m); if ($i -lt 0) { Write-Host 'Script embutido nao encontrado.' -ForegroundColor Red; exit 1 }; $c = $t.Substring($t.IndexOf([char]10, $i + 1) + 1); [IO.File]::WriteAllText($env:CPPW_PS1, $c, (New-Object Text.UTF8Encoding $true))"
if errorlevel 1 (
    echo Falha ao preparar o script.
    pause
    exit /b 1
)

powershell.exe -NoProfile -ExecutionPolicy Bypass -MTA -File "%CPPW_PS1%" -PastaLog "%CPPW_LOG%" %*
set "CPPW_CODIGO=%ERRORLEVEL%"
del /q "%CPPW_PS1%" >nul 2>&1
endlocal & exit /b %CPPW_CODIGO%

::INICIO_PS1::
<#
.SYNOPSIS
    Copia os arquivos de uma pasta local (ou de rede) para uma pasta escolhida no ProjectWise.
.DESCRIPTION
    Equivale ao "Import Directories" do ProjectWise Explorer com:
      [x] Include Subdirectories   (desligue com -SemSubpastas)
      [x] Import Files Only        (a estrutura de pastas NAO e recriada)
      [x] Import and rename duplicates

    1. Selecione a pasta de origem na janela do Windows (ou informe -Origem).
    2. Faca login no ProjectWise.
    3. Navegue ate a pasta de destino no PW (ou informe -DestinoPW).
    4. O script monta um plano: arquivos a importar e nomes que serao renomeados.
    5. Com a confirmacao COPIAR, importa todos os arquivos direto na pasta de destino.

    Nomes repetidos (entre subpastas da origem ou ja existentes no destino) recebem
    sufixo: "arquivo (1).pdf", "arquivo (2).pdf". Nada e sobrescrito.
    Para retomar uma copia interrompida sem duplicar, use -RetomarDe com o
    Resultado_*.csv da execucao anterior (o caminho aparece no fim da execucao).
    Gera CSV do plano e CSV de resultado por arquivo na pasta Logs.
    Requer ProjectWise Explorer e PWPS_DAB instalados.
.EXAMPLE
    powershell.exe -NoProfile -MTA -File ".\19 - Copiar Pasta Local para ProjectWise.ps1"
.EXAMPLE
    & '.\19 - Copiar Pasta Local para ProjectWise.ps1' -Origem 'D:\Migracao\2024_L1' -DestinoPW 'Engenharia\Concessao\Projetos\X' -Simular
#>
[CmdletBinding()]
param(
    [string]$DatasourceName,
    [string]$Origem,
    [string]$DestinoPW,
    [string]$PastaLog,
    # Monta o plano e gera o CSV, sem importar arquivos.
    [switch]$Simular,
    # Copia somente os arquivos da pasta raiz da origem, sem subpastas.
    [switch]$SemSubpastas,
    # Retomada: CSV Resultado_*.csv de uma execucao anterior; pula o que ja foi importado.
    [string]$RetomarDe,
    # Nao pede Enter ao final (uso por outro script).
    [switch]$SemPausa
)

$ErrorActionPreference = 'Stop'
$caminhoScript = $PSCommandPath
if ([string]::IsNullOrWhiteSpace($caminhoScript)) { $caminhoScript = $MyInvocation.MyCommand.Path }
if ([string]::IsNullOrWhiteSpace($caminhoScript)) { throw 'Execute o arquivo .ps1 salvo em disco.' }

# PWPS_DAB 24 exige Windows PowerShell 64 bits em MTA.
if ($PSVersionTable.PSEdition -ne 'Desktop' -or -not [Environment]::Is64BitProcess -or
    [Threading.Thread]::CurrentThread.GetApartmentState() -ne 'MTA') {
    $comando = "& '" + $caminhoScript.Replace("'", "''") + "'"
    foreach ($nome in @('DatasourceName', 'Origem', 'DestinoPW', 'PastaLog', 'RetomarDe')) {
        $valor = [string](Get-Variable -Name $nome -ValueOnly)
        if (-not [string]::IsNullOrWhiteSpace($valor)) { $comando += " -$nome '" + $valor.Replace("'", "''") + "'" }
    }
    foreach ($nome in @('Simular', 'SemSubpastas')) {
        if ((Get-Variable -Name $nome -ValueOnly).IsPresent) { $comando += " -$nome" }
    }
    $comando += ' -SemPausa'
    $comando = "try { $comando } catch { Write-Host (`$_ | Out-String) -ForegroundColor Red; Read-Host 'Pressione Enter para encerrar'; exit 1 }; Read-Host 'Execucao encerrada. Pressione Enter para fechar'"
    $codificado = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($comando))
    $executavel = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
        $executavel = Join-Path $env:SystemRoot 'Sysnative\WindowsPowerShell\v1.0\powershell.exe'
    }
    Write-Host 'Iniciando Windows PowerShell 64 bits em MTA...'
    & $executavel -NoProfile -MTA -EncodedCommand $codificado
    if ($LASTEXITCODE -ne 0) { throw 'A execucao em Windows PowerShell MTA falhou.' }
    return
}

if ([string]::IsNullOrWhiteSpace($PastaLog)) {
    $PastaLog = Join-Path (Split-Path -LiteralPath $caminhoScript) 'Logs\CopiaParaPW'
}

# ---------------------------------------------------------------------------
# Utilitarios
# ---------------------------------------------------------------------------
function Texto($Objeto, [string[]]$Nomes) {
    if ($null -eq $Objeto) { return '' }
    foreach ($nome in $Nomes) {
        $p = $Objeto.PSObject.Properties[$nome]
        if ($p -and $null -ne $p.Value -and -not [string]::IsNullOrWhiteSpace([string]$p.Value)) { return [string]$p.Value }
    }
    return ''
}
function Id-Pasta($Pasta) {
    foreach ($campo in @('ProjectID', 'FolderID', 'ID')) {
        $id = 0
        if ([int]::TryParse((Texto $Pasta @($campo)), [ref]$id) -and $id -gt 0) { return $id }
    }
    throw 'Pasta sem identificador valido.'
}
function Nome-Pasta($Pasta) { Texto $Pasta @('Name', 'FolderName', 'ProjectName', 'ObjectName') }

function Caminho-Longo([string]$Caminho) {
    # Prefixo \\?\ permite ler caminhos com mais de 260 caracteres.
    if ($Caminho.StartsWith('\\?\')) { return $Caminho }
    if ($Caminho.StartsWith('\\')) { return '\\?\UNC\' + $Caminho.Substring(2) }
    return '\\?\' + $Caminho
}
function Formatar-Tamanho([double]$Bytes) {
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N1} MB' -f ($Bytes / 1MB) }
    return '{0:N0} KB' -f ($Bytes / 1KB)
}

function Testar-SessaoPW {
    try { return [bool](Get-PWLoginStatus -ErrorAction Stop) }
    catch {
        if ($_.Exception.Message -match 'Not logged into a ProjectWise datasource') { return $false }
        throw
    }
}

function Selecionar-PastaOrigem {
    # O seletor do Windows precisa de STA; a sessao do PW fica em MTA.
    $codigoSeletor = @'
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()
$dialogo = New-Object System.Windows.Forms.FolderBrowserDialog
$dialogo.Description = 'Selecione a pasta de ORIGEM que sera copiada para o ProjectWise'
$dialogo.ShowNewFolderButton = $false
try {
    if ($dialogo.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { [Console]::Out.Write($dialogo.SelectedPath) }
}
finally { $dialogo.Dispose() }
'@
    $codificado = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($codigoSeletor))
    $executavel = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Write-Host 'Abrindo a janela para selecionar a pasta de origem...' -ForegroundColor Cyan
    $resultado = & $executavel -NoProfile -STA -EncodedCommand $codificado
    if ($LASTEXITCODE -ne 0) { throw 'Nao foi possivel abrir a janela de selecao da origem.' }
    $pasta = ($resultado | Out-String).Trim()
    if ([string]::IsNullOrWhiteSpace($pasta)) { return $null }
    return $pasta
}

# ---------------------------------------------------------------------------
# Navegacao no ProjectWise
# ---------------------------------------------------------------------------
function Filhos-PW($Pasta) {
    $avisos = @()
    if ($null -eq $Pasta) {
        $resultado = @(Get-PWFoldersImmediateChildren -Root -ErrorAction Stop)
    }
    else {
        $resultado = @(Get-PWFoldersImmediateChildren -FolderID (Id-Pasta $Pasta) -ErrorAction Stop -WarningAction SilentlyContinue -WarningVariable avisos)
        foreach ($aviso in $avisos) {
            if ([string]$aviso -notmatch '^\s*No immediate child folders found\.?\s*$') { throw "Falha ao listar subpastas: $aviso" }
        }
    }
    @($resultado | Where-Object { $null -ne $_ -and $_ -isnot [bool] } | Sort-Object { Nome-Pasta $_ })
}

function Obter-PastaPW([string]$Caminho) {
    $pasta = @(Get-PWFolders -FolderPath $Caminho -JustOne -ErrorAction SilentlyContinue -WarningAction SilentlyContinue |
        Where-Object { $null -ne $_ -and $_ -isnot [bool] })
    if ($pasta.Count -ne 1) { return $null }
    $folha = Split-Path -Path $Caminho -Leaf
    if ((Nome-Pasta $pasta[0]) -ine $folha) { return $null }
    return $pasta[0]
}

function Navegar-DestinoPW {
    $pilha = New-Object System.Collections.ArrayList   # pastas abertas, da raiz ate a atual
    while ($true) {
        $atual = if ($pilha.Count -gt 0) { $pilha[$pilha.Count - 1] } else { $null }
        $caminho = (@($pilha | ForEach-Object { Nome-Pasta $_ }) -join '\')
        $filhos = @(Filhos-PW $atual)

        Write-Host ''
        Write-Host ('Pasta atual: ' + $(if ($caminho) { $caminho } else { '(raiz do datasource)' })) -ForegroundColor Cyan
        for ($i = 0; $i -lt $filhos.Count; $i++) {
            $nome = Nome-Pasta $filhos[$i]
            $descricao = Texto $filhos[$i] @('Description')
            $rotulo = if ($descricao -and $descricao -ne $nome) { "$nome  ($descricao)" } else { $nome }
            Write-Host ('{0,4} - {1}' -f ($i + 1), $rotulo)
        }
        if ($filhos.Count -eq 0) { Write-Host '     (sem subpastas)' -ForegroundColor DarkGray }

        $opcoes = @('numero abre a subpasta')
        if ($atual) { $opcoes += 'S usa ESTA pasta como destino'; $opcoes += 'V volta' }
        $opcoes += 'Q cancela'
        $entrada = (Read-Host ($opcoes -join '; ')).Trim()

        if ($entrada -ieq 'Q') { throw 'Operacao cancelada pelo usuario.' }
        if ($entrada -ieq 'V' -and $pilha.Count -gt 0) { $pilha.RemoveAt($pilha.Count - 1); continue }
        if ($entrada -ieq 'S' -and $atual) {
            return [PSCustomObject]@{ Pasta = $atual; Caminho = $caminho }
        }
        $numero = 0
        if ([int]::TryParse($entrada, [ref]$numero) -and $numero -ge 1 -and $numero -le $filhos.Count) {
            [void]$pilha.Add($filhos[$numero - 1])
            continue
        }
        Write-Host 'Opcao invalida.' -ForegroundColor Yellow
    }
}

function Nomes-Documentos([string]$CaminhoPW) {
    # Nomes e nomes de arquivo ja existentes na pasta, sem diferenciar maiusculas.
    $nomes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $docs = @(Get-PWDocumentsBySearch -FolderPath $CaminhoPW -JustThisFolder -ErrorAction Stop -WarningAction SilentlyContinue |
        Where-Object { $null -ne $_ -and $_ -isnot [bool] })
    foreach ($d in $docs) {
        foreach ($n in @((Texto $d @('Name')), (Texto $d @('FileName')))) { if ($n) { [void]$nomes.Add($n) } }
    }
    return ,$nomes
}

# ---------------------------------------------------------------------------
# Execucao
# ---------------------------------------------------------------------------
$loginCriado = $false
try {
    Import-Module PWPS_DAB -ErrorAction Stop -WarningAction SilentlyContinue

    # 1. Origem
    if ([string]::IsNullOrWhiteSpace($Origem)) { $Origem = Selecionar-PastaOrigem }
    if ([string]::IsNullOrWhiteSpace($Origem)) { throw 'Nenhuma pasta de origem selecionada.' }
    if (-not [IO.Directory]::Exists((Caminho-Longo $Origem))) { throw "Pasta de origem nao acessivel: $Origem" }
    $Origem = $Origem.TrimEnd('\')
    Write-Host "Origem: $Origem" -ForegroundColor Green

    # 2. Login
    if (-not (Testar-SessaoPW)) {
        $login = @{ UseGui = $true; DoNotCreateWorkingDirectory = $true; ErrorAction = 'Stop' }
        if ($DatasourceName) { $login.DatasourceName = $DatasourceName }
        if (-not (New-PWLogin @login)) { throw 'Login cancelado ou nao concluido.' }
        $loginCriado = $true
    }
    Get-PWCurrentDatasource | Format-List | Out-Host

    # 3. Destino
    if ([string]::IsNullOrWhiteSpace($DestinoPW)) {
        $escolha = Navegar-DestinoPW
        $pastaDestino = $escolha.Pasta
        $DestinoPW = $escolha.Caminho
    }
    else {
        $DestinoPW = $DestinoPW.Trim('\')
        $pastaDestino = Obter-PastaPW $DestinoPW
        if (-not $pastaDestino) { throw "Pasta de destino nao encontrada no ProjectWise: $DestinoPW" }
    }
    Write-Host "Destino PW: $DestinoPW" -ForegroundColor Green

    # 4. Inventario local (todos os arquivos, sem a estrutura de pastas)
    Write-Host "`nLendo arquivos da origem..." -ForegroundColor Cyan
    $origemLonga = Caminho-Longo $Origem
    $opcaoBusca = if ($SemSubpastas) { [IO.SearchOption]::TopDirectoryOnly } else { [IO.SearchOption]::AllDirectories }
    # Ordem fixa por caminho: a mesma origem sempre gera os mesmos nomes renomeados.
    $arquivosLocais = @([IO.Directory]::EnumerateFiles($origemLonga, '*', $opcaoBusca) | Sort-Object { $_.ToLowerInvariant() })

    Write-Host 'Lendo documentos ja existentes no destino...' -ForegroundColor Cyan
    $existentes = Nomes-Documentos $DestinoPW
    $planejados = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)

    # Retomada: arquivos marcados como Importado no CSV de resultado anterior.
    $jaImportados = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    if ($RetomarDe) {
        if (-not (Test-Path -LiteralPath $RetomarDe)) { throw "CSV de resultado nao encontrado: $RetomarDe" }
        Import-Csv -LiteralPath $RetomarDe -Delimiter ';' |
            Where-Object { $_.Resultado -eq 'Importado' -and $_.Origem } |
            ForEach-Object { [void]$jaImportados.Add($_.Origem) }
        Write-Host "Retomada: $($jaImportados.Count) arquivo(s) ja importados serao pulados." -ForegroundColor Cyan
    }

    function Nome-Numerado([string]$Nome, [int]$K) {
        if ($K -eq 0) { return $Nome }
        $ext = [IO.Path]::GetExtension($Nome)
        return [IO.Path]::GetFileNameWithoutExtension($Nome) + " ($K)" + $ext
    }

    $plano = New-Object System.Collections.ArrayList
    foreach ($arq in $arquivosLocais) {
        $nome = [IO.Path]::GetFileName($arq)
        $origemNormal = $arq.Replace('\\?\UNC\', '\\').Replace('\\?\', '')
        $info = New-Object IO.FileInfo $arq
        $acao = 'Importar'; $obs = @()

        if ($jaImportados.Contains($origemNormal)) {
            $acao = 'Ignorar'; $obs += 'Ja importado na execucao anterior'
            $nomeFinal = $nome
        }
        else {
            # Igual ao "Import and rename duplicates" do PW: nunca sobrescreve, renomeia.
            $k = 0
            $nomeFinal = $nome
            while ($existentes.Contains($nomeFinal) -or $planejados.Contains($nomeFinal)) { $k++; $nomeFinal = Nome-Numerado $nome $k }
            [void]$planejados.Add($nomeFinal)
        }
        if ($acao -eq 'Importar' -and $nomeFinal -ne $nome) { $obs += "Duplicado: renomeado de '$nome'" }
        if ($info.Length -eq 0) { $obs += 'Arquivo vazio (0 bytes)' }

        [void]$plano.Add([PSCustomObject]@{
            Acao          = $acao
            NomeNoPW      = $nomeFinal
            NomeOriginal  = $nome
            Origem        = $origemNormal
            TamanhoByte   = $info.Length
            Observacao    = ($obs -join '; ')
            Resultado     = ''
            DocumentID    = ''
            DataHora      = ''
        })
    }

    $importar = @($plano | Where-Object Acao -eq 'Importar')
    $ignorar = @($plano | Where-Object Acao -eq 'Ignorar')
    $renomeados = @($importar | Where-Object { $_.NomeNoPW -ne $_.NomeOriginal })
    $bytes = ($importar | Measure-Object TamanhoByte -Sum).Sum

    New-Item -ItemType Directory -Path $PastaLog -Force | Out-Null
    $carimbo = Get-Date -Format 'yyyyMMdd_HHmmss'
    $csvPlano = Join-Path $PastaLog "Plano_$carimbo.csv"
    $csvResultado = Join-Path $PastaLog "Resultado_$carimbo.csv"
    $plano | Select-Object Acao, NomeNoPW, NomeOriginal, Origem, TamanhoByte, Observacao |
        Export-Csv -Path $csvPlano -NoTypeInformation -Delimiter ';' -Encoding UTF8

    Write-Host "`n=========== PLANO ===========" -ForegroundColor Cyan
    Write-Host "Origem ............ $Origem $(if ($SemSubpastas) { '(sem subpastas)' } else { '(com subpastas)' })"
    Write-Host "Destino PW ........ $DestinoPW (somente arquivos, sem criar pastas)"
    Write-Host "Arquivos a copiar . $($importar.Count) ($(Formatar-Tamanho ([double]$bytes)))"
    Write-Host "Renomeados ........ $($renomeados.Count) (nome repetido)"
    if ($RetomarDe) { Write-Host "Ja importados ..... $($ignorar.Count) (serao pulados)" }
    Write-Host "Plano salvo em .... $csvPlano"
    $renomeados | Select-Object -First 10 | ForEach-Object { Write-Host "  $($_.NomeOriginal) -> $($_.NomeNoPW)" -ForegroundColor DarkYellow }
    if ($renomeados.Count -gt 10) { Write-Host "  ... e mais $($renomeados.Count - 10) (veja o CSV)" -ForegroundColor DarkYellow }

    if ($Simular) { Write-Host "`nSimulacao: nada foi alterado no ProjectWise." -ForegroundColor Yellow; return }
    if ($importar.Count -eq 0) { Write-Host "`nNada a copiar." -ForegroundColor Yellow; return }
    if ((Read-Host "`nDigite COPIAR para executar; outra resposta encerra").Trim() -cne 'COPIAR') {
        Write-Host 'Execucao cancelada. Nada foi alterado.' -ForegroundColor Yellow
        return
    }

    # 5. Importa arquivos na pasta de destino
    $temp = Join-Path $env:TEMP ('CopiaParaPW_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $ok = 0; $erro = 0; $n = 0
    foreach ($item in $plano) {
        if ($item.Acao -ne 'Importar') {
            $item.Resultado = 'Ignorado'
            $item | Export-Csv -Path $csvResultado -NoTypeInformation -Delimiter ';' -Encoding UTF8 -Append
            continue
        }
        $n++
        Write-Progress -Activity 'Copiando para o ProjectWise' -Status "$n de $($importar.Count): $($item.NomeNoPW)" -PercentComplete ([int](100 * $n / $importar.Count))
        $item.DataHora = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        $arquivoTemp = $null
        try {
            $caminhoArquivo = $item.Origem
            if ($item.NomeNoPW -ne $item.NomeOriginal -or $caminhoArquivo.Length -ge 250) {
                # Renomeado ou caminho longo: copia para pasta temporaria com o nome final,
                # assim o nome do arquivo no PW tambem fica sem duplicidade.
                New-Item -ItemType Directory -Path $temp -Force | Out-Null
                $arquivoTemp = Join-Path $temp $item.NomeNoPW
                [IO.File]::Copy((Caminho-Longo $item.Origem), $arquivoTemp, $true)
                $caminhoArquivo = $arquivoTemp
            }
            $doc = New-PWDocument -InputFolders $pastaDestino -FilePath $caminhoArquivo -DocumentName $item.NomeNoPW -ErrorAction Stop
            if (-not $doc) { throw 'O ProjectWise nao confirmou a importacao.' }
            $item.Resultado = 'Importado'
            $item.DocumentID = Texto $doc @('DocumentID', 'ID')
            $ok++
        }
        catch {
            $item.Resultado = 'Erro'
            $item.Observacao = (@($item.Observacao, $_.Exception.Message) | Where-Object { $_ }) -join '; '
            $erro++
            Write-Host "Erro: $($item.Origem) -> $($_.Exception.Message)" -ForegroundColor Red
        }
        finally {
            if ($arquivoTemp -and (Test-Path -LiteralPath $arquivoTemp)) { Remove-Item -LiteralPath $arquivoTemp -Force }
        }
        $item | Export-Csv -Path $csvResultado -NoTypeInformation -Delimiter ';' -Encoding UTF8 -Append
    }
    Write-Progress -Activity 'Copiando para o ProjectWise' -Completed
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }

    Write-Host "`n========= RESULTADO =========" -ForegroundColor Cyan
    Write-Host "Importados ........ $ok" -ForegroundColor Green
    Write-Host "Renomeados ........ $($renomeados.Count)"
    if ($RetomarDe) { Write-Host "Pulados ........... $($ignorar.Count)" }
    Write-Host "Erros ............. $erro" -ForegroundColor $(if ($erro) { 'Red' } else { 'Gray' })
    Write-Host "Resultado em ...... $csvResultado"
    if ($erro) { Write-Host "Para tentar so o que faltou, execute novamente com: -RetomarDe `"$csvResultado`"" -ForegroundColor Yellow }
}
finally {
    if ($loginCriado) { try { Undo-PWLogin | Out-Null } catch { } }
    if (-not $SemPausa) { Read-Host "`nPressione Enter para fechar" | Out-Null }
}
