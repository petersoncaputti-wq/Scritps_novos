# O painel usa as funções e os eventos operacionais do script manual.
# A montagem da janela original, o login e o encerramento não são executados ao ler o arquivo.
function Get-AccessLogic {
    param([string]$Path)
    $source = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
    $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseInput($source,[ref]$null,[ref]$errors)
    if ($errors) { throw $errors[0] }
    $actions = @{}
    $start = $null
    foreach ($stmt in $ast.EndBlock.Statements) {
        $text = $stmt.Extent.Text
        if ($text -eq '$form = New-Object System.Windows.Forms.Form') { $start = $stmt.Extent.StartOffset }
        if (!$start -or $text -notmatch '^\$(?:script:)?(\w+)\.Add_(Click|AfterCheck|KeyDown)\(') { continue }
        $name = $Matches[1]
        if ($name -eq 'btnFechar') { continue }
        $block = $stmt.Find({param($n) $n -is [Management.Automation.Language.ScriptBlockExpressionAst]},$false)
        if (!$block -or $actions.ContainsKey($name)) { throw "Evento incompatível: $name" }
        $actions[$name] = $block.Extent.Text
    }
    if (!$start) { throw 'Não foi possível identificar a interface original da rotina 02.' }
    foreach ($name in 'TreeProjetos','TextFiltroAcessos','btnBuscarUsuario','BtnImportarUsuarios',
        'BtnRemoverUsuarioSelecionado','BtnLocalizarConcessao','BtnAplicarFiltro','BtnFiltroAvancado',
        'BtnLimparFiltro','BtnSelecionarExibidos','BtnImportarProjetosPerfis','BtnConfirmarSelecao',
        'BtnResumo','BtnLimparSelecoes','BtnExecutar') {
        if (!$actions.ContainsKey($name)) { throw "Evento ausente na rotina 02: $name" }
    }
    $logic = $source.Substring(0,$start).Replace('$PastaLog = Join-Path $PSScriptRoot "Logs"', '$PastaLog = $script:AccessLogs')
    $bindings = foreach ($name in $actions.Keys) { '$script:Handlers["' + $name + '"] = ' + $actions[$name] }
    [scriptblock]::Create($logic + "`n" + ($bindings -join "`n"))
}

function Open-GerenciarAcessosPanel {
    param(
        [Parameter(Mandatory)][Windows.Forms.Control]$Parent,
        [Parameter(Mandatory)][string]$CentralRoot,
        [Parameter(Mandatory)][scriptblock]$OnBack
    )
    $original = Join-Path $CentralRoot '..\ExecucaoManualUsuario\02 - Gerenciar Acessos de Projetos.ps1'
    $logic = Get-AccessLogic $original
    $view = Join-Path $CentralRoot 'Rotinas\02-GerenciarAcessos\Interface.Acessos.ps1'
    $state = [pscustomobject]@{
        Process=$null; Running=$false; ClosePanel=$OnBack; ApplyTheme=$null
        Module=$null; Palette=$script:Palette; Fonts=$script:HomeFonts
        Logs=(Join-Path $CentralRoot 'Logs\02-GerenciarAcessos')
        PaintBox=${function:Paint-Box}
    }
    $Parent.Tag=$state
    $module = New-Module -Name ('CentralAcessos_'+[Guid]::NewGuid().ToString('N')) -ArgumentList @($logic,$view,$Parent,$state) -ScriptBlock {
        param($logicCode,$viewPath,$panel,$state)
        $script:AccessLogs=$state.Logs
        $script:Handlers=@{}
        . $logicCode
        . $viewPath
    }
    $state.Module=$module
    $state.ApplyTheme = {param($palette) & $module {param($p) Set-AccessTheme $p} $palette}.GetNewClosure()
    $filter = & $module { $script:TextFiltroAcessos }
    Set-TemaTextoExemplo $filter 'Buscar projeto, grupo ou lista'
    $Parent.Add_Disposed({ & $module { Close-AccessView } }.GetNewClosure())
    & $module { Start-AccessView }
}
