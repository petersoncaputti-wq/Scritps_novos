<#
.SYNOPSIS
    Conta quantos projetos existem em cada concessao do ProjectWise.
.DESCRIPTION
    Percorre a estrutura Engenharia\<Concessao>\Projetos (mesma logica do
    script 09) e conta as pastas de projeto diretamente abaixo de "Projetos"
    em TODAS as concessoes. Mostra o resumo na tela e exporta um Excel
    (ou CSV, se o modulo ImportExcel nao estiver instalado) com duas abas:
    Resumo (total por concessao) e Projetos (lista detalhada).

    Conta tambem os documentos de cada projeto (incluindo todas as subpastas,
    mesma logica do script 14) e soma por concessao. A contagem de arquivos e
    mais lenta (uma busca por projeto); use -SemArquivos para contar so projetos.
    Por padrao considera documentos atuais; -IncluirVersoes inclui o historico.
    Apos o login, lista as concessoes de Engenharia em um menu numerado:
    escolha uma concessao ou 0 para todas. -Concessao pula o menu e filtra
    pelo nome (aceita curingas, ex.: 'Eco101' ou 'Eco*').

    Na janela de login, selecione o datasource e a autenticacao Bentley IMS.
    Conta apenas o que o usuario conectado consegue enxergar.
    Requer ProjectWise Explorer, CONNECTION Client e PWPS_DAB instalados.
.EXAMPLE
    powershell.exe -NoProfile -MTA -File ".\20 - Contar Projetos por Concessao.ps1"
.EXAMPLE
    .\20 - Contar Projetos por Concessao.ps1 -SemArquivos
.EXAMPLE
    .\20 - Contar Projetos por Concessao.ps1 -Concessao 'Eco*' -IncluirVersoes -SemExportar
#>
[CmdletBinding()]
param(
    [string]$DatasourceName = '',
    [string]$PastaSaida = '',
    [string]$Concessao = '',
    [switch]$SemExportar,
    [switch]$SemArquivos,
    [switch]$IncluirVersoes
)
$ContarArquivos = -not $SemArquivos

$ErrorActionPreference = 'Stop'

# A importacao do PWPS_DAB 24 requer Windows PowerShell em MTA.
if ($PSVersionTable.PSEdition -ne 'Desktop' -or
    [System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'MTA') {
    if ([string]::IsNullOrWhiteSpace($PSCommandPath)) {
        throw 'Salve o script e execute o arquivo completo para abrir a sessao MTA.'
    }
    $arquivoLiteral = "'" + $PSCommandPath.Replace("'", "''") + "'"
    $datasourceLiteral = "'" + $DatasourceName.Replace("'", "''") + "'"
    $saidaLiteral = "'" + ([string]$PastaSaida).Replace("'", "''") + "'"
    $concessaoLiteral = "'" + ([string]$Concessao).Replace("'", "''") + "'"
    $comando = "& $arquivoLiteral -DatasourceName $datasourceLiteral -PastaSaida $saidaLiteral -Concessao $concessaoLiteral"
    if ($SemExportar) { $comando += ' -SemExportar' }
    if ($SemArquivos) { $comando += ' -SemArquivos' }
    if ($IncluirVersoes) { $comando += ' -IncluirVersoes' }
    $comandoCodificado = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($comando))
    $executavel = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
        $executavel = Join-Path $env:SystemRoot 'Sysnative\WindowsPowerShell\v1.0\powershell.exe'
    }
    $processo = Start-Process -FilePath $executavel -WindowStyle Normal -PassThru `
        -ArgumentList @('-NoProfile', '-MTA', '-NoExit', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $comandoCodificado)
    Write-Host "Windows PowerShell MTA aberto (PID $($processo.Id)). Continue na nova janela." -ForegroundColor Cyan
    return
}

# =======================================================
# Configuracoes
# =======================================================
$NomesPossiveisEngenhariaRaiz = @('Engenharia', 'Engineering')
$NomesPossiveisPastaProjetos = @('Projetos', 'Projeto', 'Projects', 'Project')

# =======================================================
# Utilitarios
# =======================================================
function Get-ValorPropriedade {
    param([object]$Objeto, [string[]]$Nomes)
    if ($null -eq $Objeto) { return '' }
    foreach ($nome in $Nomes) {
        $prop = $Objeto.PSObject.Properties[$nome]
        if ($prop -and $null -ne $prop.Value) {
            $valor = $prop.Value.ToString().Trim()
            if ($valor -ne '') { return $valor }
        }
    }
    return ''
}

function Get-IdPasta   { param([object]$Pasta) Get-ValorPropriedade $Pasta @('ProjectID', 'FolderID', 'Id', 'ID') }
function Get-NomePasta { param([object]$Pasta) Get-ValorPropriedade $Pasta @('Name', 'FolderName', 'ProjectName', 'ObjectName') }

function ConvertTo-TextoNormalizado {
    param([string]$Texto)
    if ([string]::IsNullOrWhiteSpace($Texto)) { return '' }
    return (($Texto.Trim().ToLowerInvariant()) -replace '\s+', ' ')
}

# Retorna a pasta cujo nome bate (exato, depois parcial) ou $null.
function Find-PastaPorNome {
    param([array]$Pastas, [string[]]$NomesPossiveis)
    $alvos = @($NomesPossiveis | ForEach-Object { ConvertTo-TextoNormalizado $_ })
    $exata = $Pastas | Where-Object { $alvos -contains (ConvertTo-TextoNormalizado (Get-NomePasta $_)) } |
        Select-Object -First 1
    if ($exata) { return $exata }
    return $Pastas | Where-Object {
        $nome = ConvertTo-TextoNormalizado (Get-NomePasta $_)
        foreach ($a in $alvos) { if ($nome -like "*$a*") { return $true } }
        return $false
    } | Select-Object -First 1
}

function Get-Subpastas {
    param([string]$FolderId)
    return @(Get-PWFoldersImmediateChildren -FolderID $FolderId -ErrorAction Stop | Where-Object { $null -ne $_ })
}

# Conta documentos da pasta e de todas as subpastas (mesma busca do script 14).
function Get-QuantidadeDocumentos {
    param([string]$FolderId, [bool]$ComVersoes)
    $id = 0
    if (-not [int]::TryParse($FolderId, [ref]$id) -or $id -le 0) { throw "FolderID invalido: $FolderId" }
    $medida = Get-PWDocumentsBySearch -FolderID $id -JustThisFolder:$false -GetVersionsToo:$ComVersoes `
        -ErrorAction Stop -WarningAction SilentlyContinue |
        Where-Object { $null -ne $_ } | Measure-Object
    return [long]$medida.Count
}

# =======================================================
# Execucao
# =======================================================
$loginRealizado = $false
try {
    Import-Module PWPS_DAB -DisableNameChecking -ErrorAction Stop

    $parametrosLogin = @{ UseGui = $true; DoNotCreateWorkingDirectory = $true; ErrorAction = 'Stop' }
    if (-not [string]::IsNullOrWhiteSpace($DatasourceName)) { $parametrosLogin.DatasourceName = $DatasourceName }
    Write-Host 'Selecione o datasource e a autenticacao Bentley IMS na janela de login.' -ForegroundColor Cyan
    if (-not (New-PWLogin @parametrosLogin)) { throw 'Login cancelado ou nao concluido.' }
    $loginRealizado = $true
    $inicio = Get-Date

    # 1. Raiz -> Engenharia
    $raiz = @(Get-PWFoldersImmediateChildren -Root -ErrorAction Stop | Where-Object { $null -ne $_ })
    $engenharia = Find-PastaPorNome -Pastas $raiz -NomesPossiveis $NomesPossiveisEngenhariaRaiz
    if (-not $engenharia) {
        throw "Pasta Engenharia nao encontrada na raiz. Encontradas: $((@($raiz | ForEach-Object { Get-NomePasta $_ })) -join ', ')"
    }

    # 2. Engenharia -> concessoes
    $concessoes = @(Get-Subpastas -FolderId (Get-IdPasta $engenharia) |
        Sort-Object { (Get-NomePasta $_).ToLowerInvariant() })
    if ($concessoes.Count -eq 0) { throw 'Nenhuma concessao encontrada abaixo de Engenharia.' }
    if (-not [string]::IsNullOrWhiteSpace($Concessao)) {
        # Filtro informado por parametro (uso sem interacao).
        $disponiveis = @($concessoes | ForEach-Object { Get-NomePasta $_ })
        $concessoes = @($concessoes | Where-Object { (Get-NomePasta $_) -like $Concessao })
        if ($concessoes.Count -eq 0) {
            throw "Nenhuma concessao combina com '$Concessao'. Disponiveis: $($disponiveis -join ', ')"
        }
    }
    else {
        # Menu numerado, como nos demais scripts (09, 02...), com opcao 0 = todas.
        Write-Host ''
        Write-Host 'Concessoes encontradas:'
        Write-Host '----------------------------------------'
        Write-Host '0 - TODAS AS CONCESSOES'
        for ($k = 0; $k -lt $concessoes.Count; $k++) {
            $descricao = Get-ValorPropriedade $concessoes[$k] @('Description', 'ProjectDescription', 'FolderDescription')
            if ([string]::IsNullOrWhiteSpace($descricao)) { Write-Host "$($k + 1) - $(Get-NomePasta $concessoes[$k])" }
            else { Write-Host "$($k + 1) - $(Get-NomePasta $concessoes[$k]) | $descricao" }
        }
        Write-Host ''
        do {
            $entrada = Read-Host "Digite o numero da concessao (0 = todas, 1-$($concessoes.Count))"
            $indice = -1
            $ok = [int]::TryParse(([string]$entrada).Trim(), [ref]$indice)
        } while (-not $ok -or $indice -lt 0 -or $indice -gt $concessoes.Count)

        if ($indice -gt 0) { $concessoes = @($concessoes[$indice - 1]) }
    }
    Write-Host "Concessoes encontradas: $($concessoes.Count)" -ForegroundColor Cyan

    # 3. Para cada concessao, conta os projetos dentro de Projetos
    $resumo = New-Object System.Collections.Generic.List[object]
    $detalhe = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($itemConcessao in $concessoes) {
        $i++
        $nomeConcessao = Get-NomePasta $itemConcessao
        if ([string]::IsNullOrWhiteSpace($nomeConcessao)) { $nomeConcessao = "(sem nome - ID $(Get-IdPasta $itemConcessao))" }
        Write-Progress -Activity 'Contando projetos por concessao' -Status $nomeConcessao `
            -PercentComplete ([int](100 * $i / $concessoes.Count))

        $status = 'OK'
        $projetos = @()
        try {
            $pastaProjetos = Find-PastaPorNome -Pastas (Get-Subpastas -FolderId (Get-IdPasta $itemConcessao)) `
                -NomesPossiveis $NomesPossiveisPastaProjetos
            if (-not $pastaProjetos) {
                $status = 'Pasta Projetos nao encontrada'
            }
            else {
                $projetos = @(Get-Subpastas -FolderId (Get-IdPasta $pastaProjetos))
            }
        }
        catch {
            $status = "Erro: $($_.Exception.Message)"
        }

        $arquivosConcessao = [long]0
        $falhasArquivos = 0
        $j = 0
        foreach ($p in $projetos) {
            $j++
            $nomeProjeto = Get-NomePasta $p
            if ([string]::IsNullOrWhiteSpace($nomeProjeto)) {
                # Alguns objetos vem sem Name; usa o fim do caminho ou o ID.
                $caminhoProjeto = Get-ValorPropriedade $p @('FullPath', 'FolderPath', 'Path')
                if ($caminhoProjeto) { $nomeProjeto = Split-Path -Path $caminhoProjeto -Leaf }
                if ([string]::IsNullOrWhiteSpace($nomeProjeto)) { $nomeProjeto = "(sem nome - ID $(Get-IdPasta $p))" }
            }
            $linha = [ordered]@{
                Concessao     = $nomeConcessao
                NomeProjeto   = $nomeProjeto
                Descricao     = Get-ValorPropriedade $p @('Description', 'ProjectDescription')
                ProjectID     = Get-IdPasta $p
                IsRichProject = Get-ValorPropriedade $p @('IsRichProject')
                FullPath      = Get-ValorPropriedade $p @('FullPath', 'FolderPath', 'Path')
                CreateDate    = Get-ValorPropriedade $p @('CreateDate', 'CreationDate')
            }
            if ($ContarArquivos) {
                Write-Progress -Id 1 -ParentId 0 -Activity "Contando arquivos ($nomeConcessao)" -Status $nomeProjeto `
                    -PercentComplete ([int](100 * $j / $projetos.Count))
                try {
                    $qtd = Get-QuantidadeDocumentos -FolderId $linha.ProjectID -ComVersoes ([bool]$IncluirVersoes)
                    $linha.QtdArquivos = $qtd
                    $linha.StatusArquivos = 'OK'
                    $arquivosConcessao += $qtd
                }
                catch {
                    $linha.QtdArquivos = $null
                    $linha.StatusArquivos = "Erro: $($_.Exception.Message)"
                    $falhasArquivos++
                }
            }
            $detalhe.Add([pscustomobject]$linha)
        }
        if ($ContarArquivos) { Write-Progress -Id 1 -Activity 'Contando arquivos' -Completed }

        $ricos = @($projetos | Where-Object { (Get-ValorPropriedade $_ @('IsRichProject')) -eq 'True' }).Count
        $linhaResumo = [ordered]@{
            Concessao     = $nomeConcessao
            TotalProjetos = $projetos.Count
            ProjetosRicos = $ricos
            PastasComuns  = $projetos.Count - $ricos
        }
        if ($ContarArquivos) {
            $linhaResumo.TotalArquivos = $arquivosConcessao
            $linhaResumo.ProjetosComFalha = $falhasArquivos
            if ($falhasArquivos -gt 0 -and $status -eq 'OK') {
                $status = "Arquivos nao contados em $falhasArquivos projeto(s); ver aba Projetos"
            }
        }
        $linhaResumo.Status = $status
        $resumo.Add([pscustomobject]$linhaResumo)
    }
    Write-Progress -Activity 'Contando projetos por concessao' -Completed

    # 4. Resultado na tela
    Write-Host ''
    $resumo | Format-Table -AutoSize | Out-Host
    $total = ($resumo | Measure-Object -Property TotalProjetos -Sum).Sum
    Write-Host ("Total geral de projetos: {0:N0} em {1} concessoes" -f $total, $resumo.Count) -ForegroundColor Green
    if ($ContarArquivos) {
        $totalArquivos = ($resumo | Measure-Object -Property TotalArquivos -Sum).Sum
        $criterio = 'documentos atuais'
        if ($IncluirVersoes) { $criterio = 'documentos atuais e versoes anteriores' }
        Write-Host ("Total geral de arquivos: {0:N0} ({1})" -f $totalArquivos, $criterio) -ForegroundColor Green
    }
    Write-Host ("Duracao: {0:mm\:ss}" -f ((Get-Date) - $inicio))

    # 5. Exportacao
    if (-not $SemExportar) {
        if ([string]::IsNullOrWhiteSpace($PastaSaida)) { $PastaSaida = Join-Path $PSScriptRoot 'exports' }
        if (-not (Test-Path -LiteralPath $PastaSaida)) { New-Item -ItemType Directory -Path $PastaSaida -Force | Out-Null }
        $carimbo = Get-Date -Format 'yyyyMMdd_HHmmss'

        if (Get-Module -ListAvailable -Name ImportExcel) {
            Import-Module ImportExcel -ErrorAction Stop
            $arquivo = Join-Path $PastaSaida "Contagem_Projetos_por_Concessao_$carimbo.xlsx"
            $resumo  | Export-Excel -Path $arquivo -WorksheetName 'Resumo'   -AutoSize -FreezeTopRow -BoldTopRow -AutoFilter
            $detalhe | Export-Excel -Path $arquivo -WorksheetName 'Projetos' -AutoSize -FreezeTopRow -BoldTopRow -AutoFilter
            Write-Host "Excel gerado: $arquivo" -ForegroundColor Green
        }
        else {
            $arqResumo = Join-Path $PastaSaida "Contagem_Projetos_Resumo_$carimbo.csv"
            $arqDetalhe = Join-Path $PastaSaida "Contagem_Projetos_Detalhe_$carimbo.csv"
            $resumo  | Export-Csv -Path $arqResumo  -NoTypeInformation -Delimiter ';' -Encoding UTF8
            $detalhe | Export-Csv -Path $arqDetalhe -NoTypeInformation -Delimiter ';' -Encoding UTF8
            Write-Host "ImportExcel nao instalado; CSVs gerados:" -ForegroundColor Yellow
            Write-Host "  $arqResumo"
            Write-Host "  $arqDetalhe"
        }
    }
}
catch {
    Write-Host ''
    Write-Host "Erro: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host $_.InvocationInfo.PositionMessage -ForegroundColor DarkGray
}
finally {
    if ($loginRealizado) {
        try { Undo-PWLogin -ErrorAction Stop | Out-Null }
        catch { Write-Warning "Nao foi possivel encerrar a sessao: $($_.Exception.Message)" }
    }
}
