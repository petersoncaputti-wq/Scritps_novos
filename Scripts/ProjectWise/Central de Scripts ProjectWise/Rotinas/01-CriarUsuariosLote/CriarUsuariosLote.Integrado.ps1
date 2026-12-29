<#
.SYNOPSIS
    Cria usuários do ProjectWise em lote a partir de arquivos CSV ou Excel.

.DESCRIPTION
    Colunas aceitas na planilha:
    - Name ou UserName                          Obrigatorio
    - Description                               Opcional
    - E-mail ou Email                           Obrigatorio

    O usuário será criado sempre como Bentley IMS.
    O nome de usuário Bentley IMS será preenchido com o mesmo valor do e-mail.

.EXAMPLE
    .\03 - Criar Usuarios ProjectWise em Lote.ps1 -GerarModelo

.EXAMPLE
    .\03 - Criar Usuarios ProjectWise em Lote.ps1 -CaminhoArquivo .\usuarios_pw.csv -SomenteValidar

.EXAMPLE
    $senha = Read-Host "Senha PW" -AsSecureString
    .\03 - Criar Usuarios ProjectWise em Lote.ps1 -CaminhoArquivo .\usuarios_pw.xlsx -DatasourceName "Servidor:Datasource" -UserName "admin" -Password $senha
#>

[CmdletBinding()]
param(
    [string]$CaminhoArquivo,
    [string]$DatasourceName,
    [string]$UserName,
    [securestring]$Password,
    [switch]$BentleyIMS,
    [switch]$AtualizarExistentes,
    [switch]$SomenteValidar,
    [switch]$NaoAdicionarAcessos,
    [switch]$GerarModelo,
    [switch]$NaoPausar,
    [string]$CaminhoModelo,
    [switch]$ModoIntegrado,
    [string]$PastaSaidaDescricoes
)

Add-Type -AssemblyName System.Windows.Forms

$ErrorActionPreference = 'Stop'

$PastaLog = Join-Path $PSScriptRoot "Logs"
if (-not (Test-Path $PastaLog)) {
    New-Item -ItemType Directory -Path $PastaLog -Force | Out-Null
}

$TimeStamp = Get-Date -Format "yyyyMMdd_HHmmss"
$ArquivoLog = Join-Path $PastaLog "PW_CriarUsuariosLote_$TimeStamp.log"
$ArquivoRelatorio = Join-Path $PastaLog "PW_CriarUsuariosLote_Relatorio_$TimeStamp.csv"
$PastaUsuariosPorDescricao = Join-Path $PastaLog "UsuariosPorDescricao_$TimeStamp"

function Write-Log {
    param(
        [string]$Mensagem,
        [string]$Nivel = "INFO"
    )

    $linha = "{0} | {1} | {2}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Nivel.ToUpper(), $Mensagem
    [System.IO.File]::AppendAllText($ArquivoLog, $linha + [Environment]::NewLine)
}

function Write-Status {
    param(
        [string]$Mensagem,
        [string]$Nivel = "INFO"
    )

    Write-Log -Mensagem $Mensagem -Nivel $Nivel

    switch ($Nivel.ToUpper()) {
        "ERROR" { Write-Host $Mensagem -ForegroundColor Red }
        "WARN"  { Write-Host $Mensagem -ForegroundColor Yellow }
        "OK"    { Write-Host $Mensagem -ForegroundColor Green }
        default { Write-Host $Mensagem }
    }
}

function Pausar-Final {
    param([string]$Mensagem = "Processo finalizado. Pressione ENTER para fechar esta janela.")

    if ($NaoPausar) {
        return
    }

    try {
        Write-Host ""
        Read-Host $Mensagem | Out-Null
    }
    catch {
    }
}

function Require-Command {
    param([string[]]$Nomes)

    foreach ($nome in $Nomes) {
        if (-not (Get-Command $nome -ErrorAction SilentlyContinue)) {
            throw "Cmdlet obrigatório não encontrado: $nome. Verifique se o módulo PWPS_DAB está instalado e carregado."
        }
    }
}

function Get-ValorCampo {
    param(
        [object]$Linha,
        [string[]]$Nomes
    )

    foreach ($nome in $Nomes) {
        $prop = @($Linha.PSObject.Properties | Where-Object { $_.Name -ieq $nome } | Select-Object -First 1)
        if ($prop.Count -gt 0 -and $null -ne $prop[0].Value) {
            $valor = ([string]$prop[0].Value).Trim()
            if ($valor -ne "") {
                return $valor
            }
        }
    }

    return ""
}

function Get-ValorSeguroPropriedade {
    param(
        [object]$Objeto,
        [string[]]$PossiveisNomes
    )

    if ($null -eq $Objeto) {
        return ""
    }

    foreach ($nome in $PossiveisNomes) {
        $prop = $Objeto.PSObject.Properties[$nome]
        if ($prop -and $null -ne $prop.Value) {
            $valor = ([string]$prop.Value).Trim()
            if ($valor -ne "") {
                return $valor
            }
        }
    }

    return ""
}

function ConvertTo-BoolSeguro {
    param([string]$Valor)

    if ([string]::IsNullOrWhiteSpace($Valor)) {
        return $false
    }

    $normalizado = $Valor.Trim().ToLowerInvariant()
    return @("1", "true", "sim", "s", "yes", "y", "ims", "federado") -contains $normalizado
}

function Split-Lista {
    param([string]$Valor)

    if ([string]::IsNullOrWhiteSpace($Valor)) {
        return @()
    }

    return @(
        $Valor -split '[;|,]' |
            ForEach-Object { $_.Trim() } |
            Where-Object { $_ -ne "" } |
            Select-Object -Unique
    )
}

function Test-Email {
    param([string]$Email)

    if ([string]::IsNullOrWhiteSpace($Email)) {
        return $true
    }

    return ($Email.Trim() -match '^[^@\s]+@[^@\s]+\.[^@\s]+$')
}

function Selecionar-ArquivoEntrada {
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.InitialDirectory = [Environment]::GetFolderPath("Desktop")
    $dialog.Filter = "Planilhas Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Arquivos CSV (*.csv)|*.csv|Todos os arquivos (*.*)|*.*"
    $dialog.Title = "Selecione a planilha de usuários do ProjectWise"

    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.FileName
    }

    throw "Nenhum arquivo foi selecionado."
}

function Selecionar-PastaExtracaoUsuariosPorDescricao {
    param([string]$PastaPadrao)

    try {
        $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
        $dialog.Description = "Selecione onde salvar os arquivos Excel por descrição"
        $dialog.ShowNewFolderButton = $true

        if (Test-Path $PastaPadrao) {
            $dialog.SelectedPath = $PastaPadrao
        }
        else {
            $dialog.SelectedPath = [Environment]::GetFolderPath("Desktop")
        }

        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            return (Join-Path $dialog.SelectedPath "UsuariosPorDescricao_$TimeStamp")
        }
    }
    catch {
        Write-Log "Falha ao abrir o seletor de pasta para extração: $($_.Exception.Message)" "WARN"
    }

    Write-Status "Nenhuma pasta foi selecionada para a extração. Será utilizada a pasta padrão: $PastaPadrao" "WARN"
    return $PastaPadrao
}

function Importar-DadosUsuarios {
    param([string]$Path)

    if (-not (Test-Path $Path)) {
        throw "Arquivo não encontrado: $Path"
    }

    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($ext -in @(".xlsx", ".xlsm")) {
        Import-Module ImportExcel -ErrorAction Stop
        $dados = @(Import-Excel -Path $Path)
        $linhaInicial = 2
    }
    elseif ($ext -eq ".csv") {
        $primeiraLinha = Get-Content -Path $Path -TotalCount 1
        $qtdPontoVirgula = ([regex]::Matches($primeiraLinha, ';')).Count
        $qtdVirgula = ([regex]::Matches($primeiraLinha, ',')).Count
        $delimitador = ','
        if ($qtdPontoVirgula -gt $qtdVirgula) {
            $delimitador = ';'
        }

        $dados = @(Import-Csv -Path $Path -Delimiter $delimitador)
        $linhaInicial = 2
    }
    else {
        throw "Extensão não suportada: $ext. Use .csv, .xlsx ou .xlsm."
    }

    $indice = 0
    foreach ($linha in $dados) {
        $linha | Add-Member -NotePropertyName "__LinhaOriginal" -NotePropertyValue ($linhaInicial + $indice) -Force
        $indice++
    }

    return $dados
}

function New-RegistroUsuario {
    param([object]$Linha)

    $userName = Get-ValorCampo -Linha $Linha -Nomes @("Name", "UserName", "Usuario", "UsuarioPW", "Login", "NomeUsuario")
    $descricao = Get-ValorCampo -Linha $Linha -Nomes @("Description", "Descrition", "Descricao", "NomeCompleto", "Nome Completo")
    $email = Get-ValorCampo -Linha $Linha -Nomes @("Email", "E-mail", "Mail")
    $securityProvider = Get-ValorCampo -Linha $Linha -Nomes @("SecurityProvider", "ProvedorSeguranca", "Provedor", "Dominio", "Domain")
    $senhaTexto = Get-ValorCampo -Linha $Linha -Nomes @("Password", "Senha")
    $imsUser = $true
    $grupos = Split-Lista (Get-ValorCampo -Linha $Linha -Nomes @("Groups", "Grupos", "Grupo"))
    $userLists = Split-Lista (Get-ValorCampo -Linha $Linha -Nomes @("UserLists", "ListasUsuario", "User Lists", "UserList", "ListaUsuario"))

    return [PSCustomObject]@{
        Linha            = $Linha.__LinhaOriginal
        UserName         = $userName
        Description      = $descricao
        Email            = $email
        SecurityProvider = $securityProvider
        PasswordText     = $senhaTexto
        IMSUser          = $imsUser
        Groups           = $grupos
        UserLists        = $userLists
    }
}

function Validar-RegistroUsuario {
    param([object]$Registro)

    $erros = New-Object System.Collections.Generic.List[string]

    if ([string]::IsNullOrWhiteSpace($Registro.UserName)) {
        $erros.Add("Nome de usuário vazio")
    }

    if (-not (Test-Email -Email $Registro.Email)) {
        $erros.Add("E-mail em formato inválido")
    }

    if ([string]::IsNullOrWhiteSpace($Registro.Email)) {
        $erros.Add("E-mail vazio")
    }

    return @($erros)
}

function Conectar-ProjectWise {
    Require-Command -Nomes @("New-PWLogin", "Undo-PWLogin", "Get-PWCurrentUser")

    if ($SomenteValidar) {
        Write-Status "Modo 'Somente validar': a autenticação no ProjectWise não será realizada."
        return $null
    }

    Write-Status "Abrindo a autenticação do ProjectWise..."

    if ([string]::IsNullOrWhiteSpace($DatasourceName)) {
        $login = if ($env:PW_CENTRAL_LOGIN) { & $env:PW_CENTRAL_LOGIN } else { New-PWLogin -UseGui -ErrorAction Stop }
    }
    else {
        $parametros = @{
            DatasourceName = $DatasourceName
            ErrorAction    = "Stop"
        }

        if (-not [string]::IsNullOrWhiteSpace($UserName)) {
            $parametros.UserName = $UserName
        }

        if ($Password) {
            $parametros.Password = $Password
        }

        if ($BentleyIMS) {
            $parametros.BentleyIMS = $true
        }

        $login = New-PWLogin @parametros
    }

    $usuarioAtual = Get-PWCurrentUser -ErrorAction SilentlyContinue
    $nomeAtual = Get-ValorSeguroPropriedade -Objeto $usuarioAtual -PossiveisNomes @("Name", "UserName", "LoginName")
    Write-Status "Autenticação realizada. Usuário atual: $nomeAtual" "OK"

    return $login
}

function Buscar-UsuarioPW {
    param([object]$Registro)

    $resultado = Test-UsuarioExistePW -Registro $Registro
    if ($resultado.ConflitoNome) {
        throw "Conflito de login ao localizar o cadastro. Nenhuma identidade foi alterada."
    }
    if ($resultado.Existe) {
        return $resultado.Usuario
    }

    return $null
}

function Test-UsuarioExistePW {
    param([object]$Registro)

    $resultado = [PSCustomObject]@{
        Existe       = $false
        Usuario      = $null
        EncontradoPor = ""
        ConflitoNome = $false
        EmailConflitante = ""
    }

    # E-mail identifica o cadastro; nome/login sozinho pode pertencer a um homonimo.
    if ([string]::IsNullOrWhiteSpace($Registro.Email)) {
        throw "Não é possível identificar o usuário sem e-mail."
    }

    $email = $Registro.Email.Trim()
    $usuariosPorEmail = @(Get-PWUsersByMatch -Email $email -ErrorAction Stop)
    $usuariosPorEmail = @($usuariosPorEmail | Where-Object {
        (Get-ValorSeguroPropriedade -Objeto $_ -PossiveisNomes @("Email", "EMail", "Mail")).Trim() -ieq $email
    })

    if ($usuariosPorEmail.Count -gt 1) {
        throw "Mais de um cadastro possui o e-mail '$email'. Revise os cadastros antes de processar esta linha."
    }

    if ($usuariosPorEmail.Count -eq 1) {
        $resultado.Existe = $true
        $resultado.Usuario = $usuariosPorEmail[0]
        $resultado.EncontradoPor = "E-mail"
        return $resultado
    }

    if (-not [string]::IsNullOrWhiteSpace($Registro.UserName)) {
        $nome = $Registro.UserName.Trim()
        $usuariosPorNome = @(Get-PWUsersByMatch -UserName $nome -ErrorAction Stop)
        $usuariosPorNome = @($usuariosPorNome | Where-Object {
            (Get-ValorSeguroPropriedade -Objeto $_ -PossiveisNomes @("Name", "UserName", "LoginName")).Trim() -ieq $nome
        })

        if ($usuariosPorNome.Count -gt 0) {
            $emailExistente = Get-ValorSeguroPropriedade -Objeto $usuariosPorNome[0] -PossiveisNomes @("Email", "EMail", "Mail")
            $resultado.ConflitoNome = $true
            $resultado.EmailConflitante = $emailExistente
        }
    }

    return $resultado
}

function Solicitar-NomeAlternativo {
    param([object]$Registro, [string]$EmailConflitante)

    $janela = New-Object System.Windows.Forms.Form
    $janela.Text = 'Nome de usuario ja cadastrado'
    $janela.Size = New-Object System.Drawing.Size(560, 260)
    $janela.StartPosition = 'CenterScreen'
    $janela.FormBorderStyle = 'FixedDialog'
    $janela.MaximizeBox = $false
    $janela.MinimizeBox = $false
    $janela.TopMost = $true
    $texto = New-Object System.Windows.Forms.Label
    $texto.Location = New-Object System.Drawing.Point(15, 15)
    $texto.Size = New-Object System.Drawing.Size(515, 115)
    $texto.Text = "Linha $($Registro.Linha): $($Registro.UserName)`r`nE-mail da nova pessoa: $($Registro.Email)`r`nE-mail do cadastro que ocupa esse nome: $EmailConflitante`r`n`r`nInforme outro nome de usuario para criar a nova pessoa."
    $campo = New-Object System.Windows.Forms.TextBox
    $campo.Location = New-Object System.Drawing.Point(15, 135)
    $campo.Width = 515
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'Verificar nome'
    $ok.Location = New-Object System.Drawing.Point(285, 175)
    $ok.Width = 120
    $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $cancelar = New-Object System.Windows.Forms.Button
    $cancelar.Text = 'Cancelar linha'
    $cancelar.Location = New-Object System.Drawing.Point(410, 175)
    $cancelar.Width = 120
    $cancelar.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $janela.Controls.AddRange(@($texto, $campo, $ok, $cancelar))
    $janela.AcceptButton = $ok
    $janela.CancelButton = $cancelar
    try {
        if ($janela.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
        return $campo.Text.Trim()
    }
    finally { $janela.Dispose() }
}

function Resolver-NomeUsuarioPW {
    param([object]$Registro)

    while ($true) {
        $verificacao = Test-UsuarioExistePW -Registro $Registro
        if (-not $verificacao.ConflitoNome) { return $verificacao }
        Write-Status "Linha $($Registro.Linha): login ocupado por outro e-mail. Aguardando nome alternativo." "WARN"
        $alternativo = Solicitar-NomeAlternativo -Registro $Registro -EmailConflitante $verificacao.EmailConflitante
        if ($null -eq $alternativo) {
            throw "Cadastro cancelado pelo operador ao solicitar nome alternativo. Nenhum cadastro ou acesso foi alterado para esta linha."
        }
        if ([string]::IsNullOrWhiteSpace($alternativo)) { continue }
        $Registro.UserName = $alternativo.Trim()
    }
}

function Criar-UsuarioPW {
    param([object]$Registro)

    $parametros = @{
        UserNames   = @($Registro.UserName)
        Email       = $Registro.Email
        IMSUser     = $true
        ErrorAction = "Stop"
    }

    if (-not [string]::IsNullOrWhiteSpace($Registro.Description)) {
        $parametros.Description = $Registro.Description
    }

    New-PWUserSimple @parametros | Out-Null
    $usuario = Buscar-UsuarioPW -Registro $Registro

    if ($usuario) {
        Set-IdentidadeBentleyIMS -Usuario $usuario -Email $Registro.Email
    }

    return $usuario
}

function Atualizar-UsuarioPW {
    param(
        [object]$Usuario,
        [object]$Registro
    )

    $parametros = @{
        InputUser   = $Usuario
        ErrorAction = "Stop"
    }

    if (-not [string]::IsNullOrWhiteSpace($Registro.Description)) {
        $parametros.Description = $Registro.Description
    }

    if (-not [string]::IsNullOrWhiteSpace($Registro.Email)) {
        $parametros.Email = $Registro.Email
    }

    if ($parametros.Keys.Count -gt 2) {
        Update-PWUserProperties @parametros | Out-Null
    }

    Set-IdentidadeBentleyIMS -Usuario $Usuario -Email $Registro.Email
}

function Set-IdentidadeBentleyIMS {
    param(
        [object]$Usuario,
        [string]$Email
    )

    if ([string]::IsNullOrWhiteSpace($Email)) {
        throw "Não foi possível definir o nome de usuário Bentley IMS porque o e-mail está vazio."
    }

    Set-PWUserIdentity -Users @($Usuario) -Identity $Email -ErrorAction Stop | Out-Null
}

function Test-UsuarioEmColecao {
    param(
        [object]$Usuario,
        [object[]]$Membros
    )

    $userId = Get-ValorSeguroPropriedade -Objeto $Usuario -PossiveisNomes @("UserID", "UserId", "ID", "Id")
    $userName = Get-ValorSeguroPropriedade -Objeto $Usuario -PossiveisNomes @("Name", "UserName", "LoginName")
    $email = Get-ValorSeguroPropriedade -Objeto $Usuario -PossiveisNomes @("Email", "EMail", "Mail")

    foreach ($membro in $Membros) {
        $membroId = Get-ValorSeguroPropriedade -Objeto $membro -PossiveisNomes @("UserID", "UserId", "ID", "Id")
        $membroNome = Get-ValorSeguroPropriedade -Objeto $membro -PossiveisNomes @("Name", "UserName", "LoginName")
        $membroEmail = Get-ValorSeguroPropriedade -Objeto $membro -PossiveisNomes @("Email", "EMail", "Mail")

        if ($userId -ne "" -and $membroId -ne "" -and $userId -eq $membroId) {
            return $true
        }

        if ($userName -ne "" -and $membroNome -ne "" -and $userName -ieq $membroNome) {
            return $true
        }

        if ($email -ne "" -and $membroEmail -ne "" -and $email -ieq $membroEmail) {
            return $true
        }
    }

    return $false
}

function Add-UsuarioEmAcessos {
    param(
        [object]$Usuario,
        [object]$Registro
    )

    $resultados = New-Object System.Collections.Generic.List[string]

    if ($NaoAdicionarAcessos) {
        return "Adição a grupos e listas ignorada conforme a opção selecionada"
    }

    foreach ($grupo in $Registro.Groups) {
        try {
            $membros = @(Get-PWUsersInGroup -GroupName $grupo -ErrorAction Stop)
            if (Test-UsuarioEmColecao -Usuario $Usuario -Membros $membros) {
                $resultados.Add("Grupo '$grupo': usuário já adicionado")
                continue
            }

            Add-PWUserToGroup -InputUser @($Usuario) -GroupName $grupo -ErrorAction Stop | Out-Null
            $resultados.Add("Grupo '$grupo': usuário adicionado")
        }
        catch {
            $resultados.Add("Grupo '$grupo': erro - $($_.Exception.Message)")
        }
    }

    foreach ($userList in $Registro.UserLists) {
        try {
            $membros = @(Get-PWUsersInUserList -UserList $userList -ErrorAction Stop)
            if (Test-UsuarioEmColecao -Usuario $Usuario -Membros $membros) {
                $resultados.Add("Lista de usuários '$userList': usuário já adicionado")
                continue
            }

            Add-PWUserToUserList -InputUser @($Usuario) -UserList $userList -ErrorAction Stop | Out-Null
            $resultados.Add("Lista de usuários '$userList': usuário adicionado")
        }
        catch {
            $resultados.Add("Lista de usuários '$userList': erro - $($_.Exception.Message)")
        }
    }

    if ($resultados.Count -eq 0) {
        return "Nenhum grupo ou lista de usuários informado"
    }

    return ($resultados -join " | ")
}

function New-Resultado {
    param(
        [object]$Registro,
        [string]$Status,
        [string]$Acao,
        [string]$Mensagem,
        [string]$Acessos = ""
    )

    return [PSCustomObject]@{
        Linha            = $Registro.Linha
        UserName         = $Registro.UserName
        Description      = $Registro.Description
        Email            = $Registro.Email
        SecurityProvider = $Registro.SecurityProvider
        IMSUser          = $Registro.IMSUser
        Status           = $Status
        Acao             = $Acao
        Mensagem         = $Mensagem
        Acessos          = $Acessos
    }
}

function Exportar-Modelo {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        $Path = Join-Path $PSScriptRoot "Modelo_Criacao_Usuarios_ProjectWise.xlsx"
    }

    $modelo = @(
        [PSCustomObject]@{
            Name        = "nome.sobrenome"
            Description = "Nome Sobrenome"
            "E-mail"    = "nome.sobrenome@empresa.com"
        }
    )

    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($ext -in @(".xlsx", ".xlsm")) {
        Import-Module ImportExcel -ErrorAction Stop
        $modelo | Export-Excel -Path $Path -WorksheetName "Usuarios" -AutoSize -ClearSheet
    }
    else {
        $modelo | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    }

    Write-Status "Modelo gerado em: $Path" "OK"
}

function Processar-Registros {
    param([object[]]$Registros)

    Require-Command -Nomes @(
        "Get-PWUsersByMatch",
        "New-PWUserSimple",
        "Update-PWUserProperties",
        "Set-PWUserIdentity"
    )

    $precisaAcessos = @($Registros | Where-Object { @($_.Groups).Count -gt 0 -or @($_.UserLists).Count -gt 0 }).Count -gt 0
    if ($precisaAcessos) {
        Require-Command -Nomes @(
            "Add-PWUserToGroup",
            "Add-PWUserToUserList",
            "Get-PWUsersInGroup",
            "Get-PWUsersInUserList"
        )
    }

    $resultados = New-Object System.Collections.Generic.List[object]

    foreach ($registro in $Registros) {
        try {
            $erros = @(Validar-RegistroUsuario -Registro $registro)
            if ($erros.Count -gt 0) {
                $mensagem = $erros -join "; "
                Write-Status "Linha $($registro.Linha): inválida - $mensagem" "WARN"
                $resultados.Add((New-Resultado -Registro $registro -Status "INVALIDO" -Acao "Validacao" -Mensagem $mensagem))
                continue
            }

            if ($SomenteValidar) {
                Write-Status "Linha $($registro.Linha): válida - $($registro.UserName)" "OK"
                $resultados.Add((New-Resultado -Registro $registro -Status "VALIDO" -Acao "SomenteValidar" -Mensagem "Registro validado. Nenhuma alteração foi realizada."))
                continue
            }

            $nomeSolicitado = $registro.UserName
            $verificacaoUsuario = Resolver-NomeUsuarioPW -Registro $registro
            $usuario = $verificacaoUsuario.Usuario
            $acao = ""

            if ($verificacaoUsuario.Existe) {
                if ($AtualizarExistentes) {
                    Atualizar-UsuarioPW -Usuario $usuario -Registro $registro
                    $usuario = Buscar-UsuarioPW -Registro $registro
                    $acao = "Atualizado"
                    Write-Status "Linha $($registro.Linha): usuário existente atualizado - $($registro.UserName) (localizado por $($verificacaoUsuario.EncontradoPor))" "OK"
                }
                else {
                    $acao = "JaExistia"
                    Write-Status "Linha $($registro.Linha): usuário já existente - $($registro.UserName) (localizado por $($verificacaoUsuario.EncontradoPor))" "WARN"
                }
            }
            else {
                $usuario = Criar-UsuarioPW -Registro $registro
                if (-not $usuario) {
                    throw "O cmdlet de criação foi executado, mas o usuário não foi localizado em seguida."
                }

                $acao = "Criado"
                Write-Status "Linha $($registro.Linha): usuário criado - $($registro.UserName)" "OK"
            }

            $nomeEfetivo = Get-ValorSeguroPropriedade -Objeto $usuario -PossiveisNomes @("Name", "UserName", "LoginName")
            $registro.UserName = $nomeEfetivo
            $mensagemResultado = "Registro processado com sucesso."
            if ($nomeSolicitado -ine $nomeEfetivo) {
                $mensagemResultado += " Nome solicitado: '$nomeSolicitado'; nome utilizado: '$nomeEfetivo'."
            }
            $statusAcessos = Add-UsuarioEmAcessos -Usuario $usuario -Registro $registro
            $resultados.Add((New-Resultado -Registro $registro -Status "OK" -Acao $acao -Mensagem $mensagemResultado -Acessos $statusAcessos))
        }
        catch {
            $mensagemErro = $_.Exception.Message
            Write-Status "Linha $($registro.Linha): erro - $mensagemErro" "ERROR"
            $resultados.Add((New-Resultado -Registro $registro -Status "ERRO" -Acao "Processamento" -Mensagem $mensagemErro))
        }
    }

    return $resultados.ToArray()
}

function Get-NomeArquivoSeguro {
    param(
        [string]$Nome,
        [int]$TamanhoMaximo = 80
    )

    if ([string]::IsNullOrWhiteSpace($Nome)) {
        $Nome = "SemDescricao"
    }

    $invalidos = [System.IO.Path]::GetInvalidFileNameChars()
    foreach ($char in $invalidos) {
        $Nome = $Nome.Replace($char, "_")
    }

    $Nome = ($Nome -replace '\s+', ' ').Trim()
    if ($Nome.Length -gt $TamanhoMaximo) {
        $Nome = $Nome.Substring(0, $TamanhoMaximo).Trim()
    }

    if ([string]::IsNullOrWhiteSpace($Nome)) {
        return "SemDescricao"
    }

    return $Nome
}

function Exportar-UsuariosPorDescricoes {
    param(
        [object[]]$Resultados,
        [string]$PastaDestino
    )

    $descricoes = @(
        $Resultados |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_.Description) } |
            Select-Object -ExpandProperty Description -Unique
    )

    if ($descricoes.Count -eq 0) {
        Write-Status "Nenhuma descrição foi informada na planilha. A exportação por descrição foi ignorada." "WARN"
        return @()
    }

    Import-Module ImportExcel -ErrorAction Stop

    if (-not (Test-Path $PastaDestino)) {
        New-Item -ItemType Directory -Path $PastaDestino -Force | Out-Null
    }

    $arquivos = New-Object System.Collections.Generic.List[string]

    foreach ($descricao in $descricoes) {
        Write-Status "Gerando arquivo da lista processada para a descrição: $descricao"

        $dadosExportacao = @(
            $Resultados |
                Where-Object { $_.Description -ieq $descricao } |
                Sort-Object Email, UserName |
                Select-Object Email, Description, UserName, Status, Acao, Mensagem
        )

        if ($dadosExportacao.Count -eq 0) {
            $dadosExportacao = @(
                [PSCustomObject]@{
                    Email       = ""
                    Description = $descricao
                    UserName    = ""
                    Status      = ""
                    Acao        = ""
                    Mensagem    = ""
                }
            )
        }

        $nomeBase = "Usuarios_Descricao_{0}" -f (Get-NomeArquivoSeguro -Nome $descricao)
        $arquivo = Join-Path $PastaDestino "$nomeBase.xlsx"
        $sufixo = 2
        while (Test-Path $arquivo) {
            $arquivo = Join-Path $PastaDestino ("{0}_{1}.xlsx" -f $nomeBase, $sufixo)
            $sufixo++
        }

        $dadosExportacao | Export-Excel -Path $arquivo -WorksheetName "Usuarios" -AutoSize -ClearSheet
        $arquivos.Add($arquivo)

        Write-Status "Arquivo gerado: $arquivo" "OK"
    }

    return $arquivos.ToArray()
}

function Mostrar-ResumoFinal {
    param(
        [object[]]$Resultados,
        [string]$ArquivoRelatorioFinal,
        [string[]]$ArquivosUsuariosPorDescricao
    )

    $total = @($Resultados).Count
    $criados = @($Resultados | Where-Object { $_.Status -eq "OK" -and $_.Acao -eq "Criado" }).Count
    $atualizados = @($Resultados | Where-Object { $_.Status -eq "OK" -and $_.Acao -eq "Atualizado" }).Count
    $jaExistiam = @($Resultados | Where-Object { $_.Status -eq "OK" -and $_.Acao -eq "JaExistia" }).Count
    $validos = @($Resultados | Where-Object { $_.Status -eq "VALIDO" }).Count
    $invalidos = @($Resultados | Where-Object { $_.Status -eq "INVALIDO" }).Count
    $erros = @($Resultados | Where-Object { $_.Status -eq "ERRO" }).Count

    Write-Status ""
    Write-Status "================ RESUMO FINAL ================"
    Write-Status "Total de linhas processadas : $total"
    Write-Status "Usuários criados            : $criados" "OK"
    Write-Status "Usuários atualizados        : $atualizados" "OK"
    Write-Status "Usuários já existentes      : $jaExistiam" "WARN"
    Write-Status "Linhas apenas validadas     : $validos"
    Write-Status "Linhas inválidas            : $invalidos" $(if ($invalidos -gt 0) { "WARN" } else { "OK" })
    Write-Status "Erros de processamento      : $erros" $(if ($erros -gt 0) { "ERROR" } else { "OK" })
    Write-Status "Relatório completo          : $ArquivoRelatorioFinal" "OK"
    if (@($ArquivosUsuariosPorDescricao).Count -gt 0) {
        Write-Status "Arquivos Excel por descrição:" "OK"
        foreach ($arquivo in $ArquivosUsuariosPorDescricao) {
            Write-Status "- $arquivo" "OK"
        }
    }

    $itensComProblema = @($Resultados | Where-Object { $_.Status -in @("INVALIDO", "ERRO") })
    if ($itensComProblema.Count -gt 0) {
        Write-Status ""
        Write-Status "Linhas que precisam de atenção:" "WARN"
        foreach ($item in $itensComProblema) {
            Write-Status ("- Linha {0} | {1} | {2} | {3}" -f $item.Linha, $item.Status, $item.UserName, $item.Mensagem) "WARN"
        }
    }

    $itensExistentes = @($Resultados | Where-Object { $_.Status -eq "OK" -and $_.Acao -eq "JaExistia" })
    if ($itensExistentes.Count -gt 0) {
        Write-Status ""
        Write-Status "Usuários que já existiam e não foram recriados:" "WARN"
        foreach ($item in $itensExistentes) {
            Write-Status ("- Linha {0} | {1} | {2} | {3}" -f $item.Linha, $item.Description, $item.UserName, $item.Email) "WARN"
        }
    }

    Write-Status "=============================================="
}

try {
    Write-Status "ProjectWise - criação de usuários em lote"
    if ($ModoIntegrado) {
        Write-Status "Execução iniciada pela Central de Scripts ProjectWise."
        $NaoPausar = $true
        if (-not $GerarModelo -and [string]::IsNullOrWhiteSpace($CaminhoArquivo)) {
            throw "O caminho da planilha deve ser informado no modo integrado."
        }
    }
    Write-Status "Log: $ArquivoLog"

    if ($GerarModelo) {
        Exportar-Modelo -Path $CaminhoModelo
        Pausar-Final
        return
    }

    Import-Module PWPS_DAB -ErrorAction Stop

    $login = Conectar-ProjectWise

    if ([string]::IsNullOrWhiteSpace($CaminhoArquivo)) {
        $CaminhoArquivo = Selecionar-ArquivoEntrada
    }

    Write-Status "Arquivo de entrada: $CaminhoArquivo"
    $linhas = @(Importar-DadosUsuarios -Path $CaminhoArquivo)
    if ($linhas.Count -eq 0) {
        throw "A planilha não possui registros."
    }

    $registros = @($linhas | ForEach-Object { New-RegistroUsuario -Linha $_ })
    Write-Status "Registros carregados: $($registros.Count)"

    try {
        $resultados = @(Processar-Registros -Registros $registros)
        $arquivosUsuariosPorDescricao = @()
        if (-not $ModoIntegrado) {
            $PastaUsuariosPorDescricao = Selecionar-PastaExtracaoUsuariosPorDescricao -PastaPadrao $PastaUsuariosPorDescricao
            $arquivosUsuariosPorDescricao = @(Exportar-UsuariosPorDescricoes -Resultados $resultados -PastaDestino $PastaUsuariosPorDescricao)
        }
    }
    finally {
        if ($login -and -not $SomenteValidar) {
            try {
                Undo-PWLogin -ErrorAction SilentlyContinue | Out-Null
                Write-Status "Sessão do ProjectWise encerrada."
            }
            catch {
                Write-Log "Falha ao encerrar a sessão: $($_.Exception.Message)" "WARN"
            }
        }
    }

    $resultados | Export-Csv -Path $ArquivoRelatorio -NoTypeInformation -Encoding UTF8 -Delimiter ';'

    Mostrar-ResumoFinal -Resultados $resultados -ArquivoRelatorioFinal $ArquivoRelatorio -ArquivosUsuariosPorDescricao $arquivosUsuariosPorDescricao
    Pausar-Final
}
catch {
    Write-Status "Falha geral: $($_.Exception.Message)" "ERROR"
    Pausar-Final -Mensagem "O processo terminou com erro. Pressione ENTER para fechar esta janela."
    throw
}
