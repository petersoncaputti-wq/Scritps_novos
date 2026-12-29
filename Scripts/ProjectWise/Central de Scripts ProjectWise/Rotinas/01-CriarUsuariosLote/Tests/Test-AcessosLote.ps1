# Executar apenas as funções puras do fluxo e substituir as operações externas.
$ErrorActionPreference = 'Stop'
$arquivo = Join-Path $PSScriptRoot '../CriarUsuariosLote.Integrado.ps1'
$ast = [Management.Automation.Language.Parser]::ParseFile((Resolve-Path $arquivo),[ref]$null,[ref]$null)
foreach ($nome in 'Processar-Registros','Validar-RegistroUsuario','Test-Email','New-Resultado','Add-UsuarioEmAcessos','Test-UsuarioEmColecao','Get-ValorSeguroPropriedade') {
    $fn = $ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $nome},$true)
    . ([scriptblock]::Create($fn.Extent.Text))
}
$SomenteValidar=$AtualizarExistentes=$NaoAdicionarAcessos=$false
$script:acoes=[Collections.Generic.List[string]]::new()
$existente=[pscustomobject]@{ Name='Original'; Email='pessoa@example.invalid'; ID=7 }
function Require-Command {}
function Write-Status {}
function Atualizar-UsuarioPW { throw 'Cadastro existente não deve ser alterado' }
function Resolver-NomeUsuarioPW {
    param($Registro)
    [pscustomobject]@{Existe=($Registro.Email -eq $existente.Email); Usuario=$existente; EncontradoPor='E-mail'}
}
function Criar-UsuarioPW {
    param($Registro)
    $script:acoes.Add("Criar $($Registro.UserName)")
    [pscustomobject]@{Name=$Registro.UserName;Email=$Registro.Email;ID=9}
}
function Get-PWUsersInGroup {
    param($GroupName)
    if ($GroupName -eq 'Anterior') { $existente }
    if ($GroupName -eq 'Indisponivel') {throw 'Falha simulada'}
}
function Get-PWUsersInUserList {
    param($UserList)
    if ($UserList -eq 'Anterior') { $existente }
}
function Add-PWUserToGroup {
    param($InputUser,$GroupName)
    $script:acoes.Add("Grupo $GroupName $($InputUser[0].Name)")
}
function Add-PWUserToUserList {
    param($InputUser,$UserList)
    $script:acoes.Add("Lista $UserList $($InputUser[0].Name)")
}
$rows=@(
    [pscustomobject]@{Linha=2;UserName='Outro';Email=$existente.Email;Groups=@('Anterior','Equipe','Indisponivel');UserLists=@('Anterior','ListaA')}
    [pscustomobject]@{Linha=3;UserName='Invalido';Email='incorreto';Groups=@('Equipe');UserLists=@()}
    [pscustomobject]@{Linha=4;UserName='Novo';Email='novo@example.invalid';Groups=@();UserLists=@()}
)
$res=@(Processar-Registros -Registros $rows)
if (($res.Acao -join ',') -ne 'JaExistia,Validacao,Criado') {throw ($res|Out-String)}
if (($script:acoes -join ',') -ne 'Grupo Equipe Original,Lista ListaA Original,Criar Novo') {throw ($script:acoes|Out-String)}
if ($res[0].Acessos -notmatch ': erro -' -or $res[1].Status -ne 'INVALIDO') {throw 'Falhas não identificadas'}
'OK: preservação, acesso existente, novas associações, falha de acesso, validação e continuidade do lote.'
