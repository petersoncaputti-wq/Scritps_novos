# Controles exclusivos do painel integrado. Este arquivo roda no módulo da rotina 02.
function New-AccessField {
    param($Parent,$Type,$Text,$Font='Small',$Style='Normal')
    $c=New-Object "Windows.Forms.$Type"
    $c.Text=$Text
    $c.Font=$state.Fonts[$Font]
    $c.Tag=$Style
    if ($Type -eq 'Label') {
        $c.TextAlign='MiddleLeft'
        $c.AutoEllipsis=$true
    }
    if ($Type -eq 'Button') {
        $c.FlatStyle='Flat'
        $c.FlatAppearance.BorderSize=0
        $c.Cursor='Hand'
    }
    $Parent.Controls.Add($c)
    return $c
}
function New-AccessCard {
    $card=New-AccessField $panel Panel '' Small Card
    $card.Add_Resize({$this.Invalidate()})
    $card.Add_Paint({
        param($ctl,$e)
        $e.Graphics.SmoothingMode='AntiAlias'
        & $state.PaintBox $e.Graphics $state.Palette.Card 1 1 ($ctl.Width-2) ($ctl.Height-2) 14 $state.Palette.Line
    })
    return $card
}
function New-AccessAction {
    param($Parent,$Name,$Text,$Style='Link')
    $btn=New-AccessField $Parent Button $Text Small $Style
    $btn.Name=$Name
    $btn.Add_Click({Invoke-AccessAction $this.Name})
    return $btn
}
function Set-AccessFieldTheme($c) {
    $p=$state.Palette
    $c.BackColor=$p.Card
    $c.ForeColor=$p.Ink
    switch ($c.Tag) {
        'Card' {$c.BackColor=$p.Bg}
        'Page' {$c.BackColor=$p.Bg}
        'Muted' {$c.ForeColor=$p.Muted}
        'Caption' {$c.BackColor=$p.Bg; $c.ForeColor=$p.Muted}
        'Link' {$c.ForeColor=$p.Accent}
        'Pill' {$c.BackColor=$p.Icons['Usuários'][0]; $c.ForeColor=$p.Accent}
        'Number' {$c.BackColor=$p.Bg; $c.TextAlign='MiddleCenter'}
        'Metric' {$c.BackColor=$p.Bg; $c.TextAlign='MiddleCenter'; $c.ForeColor=$p.Muted}
        'Primary' {
            $c.ForeColor=[Drawing.Color]::White
            $c.BackColor=if ($c.Enabled) {[Drawing.Color]::FromArgb(8,117,84)} else {[Drawing.Color]::Gainsboro}
        }
    }
    if ($c -is [Windows.Forms.Button]) {
        $c.FlatAppearance.MouseOverBackColor=if ($c.Tag -eq 'Primary') {[Drawing.Color]::FromArgb(5,92,67)} else {$p.Line}
        if ($c.Tag -eq 'Outline') { $c.FlatAppearance.BorderSize=1; $c.FlatAppearance.BorderColor=$p.Line }
    }
    foreach ($child in $c.Controls) {Set-AccessFieldTheme $child}
}
function Set-AccessTheme($p) {
    $state.Palette=$p
    $panel.BackColor=$p.Bg
    foreach ($c in $panel.Controls) {Set-AccessFieldTheme $c}
    $panel.Invalidate($true)
}
function Set-AccessLayout {
    if ($panel.IsDisposed -or !$script:ReadyForLayout) {return}
    $width=[math]::Max(735,$panel.ClientSize.Width)
    $height=[math]::Max(621,$panel.ClientSize.Height)
    $left=20
    $full=$width-40
    $right=[math]::Min(348,[math]::Max(246,[int]($full*0.30)))
    $main=$full-$right-15
    $top=222
    $h=$height-$top-17
    $summaryHeight=[math]::Min(267,[math]::Max(234,[int]($h*0.50)))
    $panel.SuspendLayout()
    try {
        $back.SetBounds($left,7,94,32)
        $bread.SetBounds(122,7,320,32)
        $connection.SetBounds(($width-275),7,252,32)
        $heading.SetBounds($left,40,$full,41)
        $intro.SetBounds(($left+2),83,$full,24)
        $users.SetBounds($left,118,$full,90)
        $userTitle.SetBounds(16,10,114,26)
        $chips.SetBounds(15,39,($full-332),45)
        $script:BtnImportarUsuarios.SetBounds(($full-310),26,142,38)
        $btnBuscarUsuario.SetBounds(($full-160),26,144,38)
        $projects.SetBounds($left,$top,$main,$h)
        $projectTitle.SetBounds(16,10,($main-183),32)
        $script:BtnImportarProjetosPerfis.SetBounds(($main-157),10,141,32)
        $script:LabelConcessaoAtual.SetBounds(16,52,($main-192),32)
        $script:BtnLocalizarConcessao.SetBounds(($main-174),50,158,35)
        $script:TextFiltroAcessos.SetBounds(17,101,($main-231),26)
        $script:BtnAplicarFiltro.SetBounds(($main-207),95,64,33)
        $script:BtnFiltroAvancado.SetBounds(($main-137),95,121,33)
        $script:LabelResultadoFiltro.SetBounds(16,131,($main-251),33)
        $script:BtnLimparFiltro.SetBounds(($main-236),131,83,32)
        $script:BtnSelecionarExibidos.SetBounds(($main-150),131,134,32)
        $script:TreeProjetos.SetBounds(17,171,($main-34),($h-236))
        $emptyTree.SetBounds(18,174,($main-36),($h-244))
        $marked.SetBounds(16,($h-55),($main-204),45)
        $script:BtnConfirmarSelecao.SetBounds(($main-183),($h-52),167,38)
        $x=$left+$main+15
        $review.SetBounds($x,$top,$right,$summaryHeight)
        $summaryTitle.SetBounds(15,8,($right-30),32)
        $cell=[int][math]::Floor(($right-30)/3)
        for ($i=0;$i -lt 3;$i++) {
            $metrics[$i].SetBounds((15+$cell*$i),44,($cell-1),34)
            $legends[$i].SetBounds((15+$cell*$i),78,($cell-1),24)
        }
        $hint.SetBounds(15,104,($right-30),($summaryHeight-196))
        $script:BtnResumo.SetBounds(9,($summaryHeight-91),100,32)
        $script:BtnLimparSelecoes.SetBounds(($right-136),($summaryHeight-91),127,32)
        $script:BtnExecutar.SetBounds(15,($summaryHeight-51),($right-30),38)
        $log.SetBounds($x,($top+$summaryHeight+14),$right,($h-$summaryHeight-14))
        $logTitle.SetBounds(15,9,($right-30),32)
        $script:LogBox.SetBounds(15,46,($right-30),($log.Height-62))
    } finally { $panel.ResumeLayout() }
}
function Show-AccessEmail {
    $d=[Windows.Forms.Form]::new()
    try {
        $d.Text='Adicionar usuários'
        $d.StartPosition='CenterParent'
        $d.FormBorderStyle='FixedDialog'
        $d.MaximizeBox=$d.MinimizeBox=$false
        $d.ClientSize=[Drawing.Size]::new(530,258)
        $d.BackColor=$state.Palette.Card
        $title=New-AccessField $d Label 'Buscar por e-mail' Brand
        $title.SetBounds(21,16,480,31)
        $help=New-AccessField $d Label 'Informe um ou mais endereços, um por linha.' Text Muted
        $help.SetBounds(21,49,480,26)
        $field=New-AccessField $d TextBox $textEmail.Text Text
        $field.Multiline=$field.AcceptsReturn=$true
        $field.ScrollBars='Vertical'
        $field.SetBounds(22,83,486,96)
        $cancel=New-AccessField $d Button 'Cancelar' Text Link
        $cancel.SetBounds(215,197,115,40)
        $cancel.DialogResult='Cancel'
        $d.CancelButton=$cancel
        $ok=New-AccessField $d Button 'Buscar usuários' Text Primary
        $ok.SetBounds(340,197,168,40)
        $ok.DialogResult='OK'
        foreach ($ctl in $d.Controls) {Set-AccessFieldTheme $ctl}
        $d.ActiveControl=$field
        if ($d.ShowDialog($panel.FindForm()) -ne 'OK') {return $false}
        $textEmail.Text=$field.Text
        return $true
    } finally { $d.Dispose() }
}
function Update-AccessChips {
    $chips.SuspendLayout()
    try {
        while ($chips.Controls.Count) {$chips.Controls[0].Dispose()}
        if (!$script:UsuariosSelecionados.Count) {
            $note=New-AccessField $chips Label 'Adicione usuários por e-mail ou planilha.' Small Muted
            $note.SetBounds(0,0,350,28)
            Set-AccessFieldTheme $note
        }
        for ($i=0;$i -lt $script:UsuariosSelecionados.Count;$i++) {
            $u=$script:UsuariosSelecionados[$i]
            $name=Obter-ValorSeguroPropriedade $u @('Name','UserName','FullName','Email')
            $chip=New-AccessField $chips Button "$name    ×" Small Pill
            $chip.Name=[string]$i
            $chip.AutoSize=$true
            $chip.Height=28
            $chip.Margin=[Windows.Forms.Padding]::new(0,0,7,0)
            $chip.AccessibleName="Remover $name da seleção"
            $tips.SetToolTip($chip,"$(Obter-RotuloUsuario $u)`nRemover da seleção")
            $chip.Add_Click({
                if ($state.Running) {return}
                $script:ListaUsuariosSelecionados.SelectedIndex=[int]$this.Name
                Invoke-AccessAction 'BtnRemoverUsuarioSelecionado'
            })
            Set-AccessFieldTheme $chip
        }
    } finally { $chips.ResumeLayout() }
}
function Update-AccessMetrics {
    $refresh.Stop()
    $u=@(Obter-UsuariosParaExecucao).Count
    $n=$script:SelecoesProjetos.Count
    $a=0
    foreach ($item in $script:SelecoesProjetos) {$a+=$item.AcessosSelecionados.Count}
    $metrics[0].Text=$u
    $metrics[1].Text=$n
    $metrics[2].Text=$a
    $count=0
    $projectCount=0
    foreach ($node in $script:TreeProjetos.Nodes) {
        $checked=0
        foreach ($category in $node.Nodes) {
            foreach ($leaf in $category.Nodes) {
                if ($leaf.Checked -and $leaf.Tag.NodeType -eq 'Access') { $checked++ }
            }
        }
        if ($checked) { $projectCount++; $count+=$checked }
    }
    $marked.Text="Acessos marcados na tela: $count   ·   Projetos: $projectCount"
    $hint.Text=if (!$u) {'Adicione usuários para começar.'}
        elseif (!$a) {'Confirme os acessos marcados para continuar.'}
        else {"$($u*$a) operações previstas com as seleções confirmadas."}
    $userTitle.Text="1   Usuários ($u)"
    $emptyTree.Visible=($script:TreeProjetos.Nodes.Count -eq 0)
    $emptyTree.Text=if (!$u) {'Adicione usuários para escolher a concessão.'}
        elseif (!$script:ConcessaoSelecionada) {'Selecione uma concessão para consultar os projetos.'}
        else {'Nenhum projeto encontrado. Confira os filtros.'}
    $script:BtnExecutar.Enabled=($a -gt 0 -and $u -gt 0 -and !$state.Running)
    $script:BtnConfirmarSelecao.Enabled=($count -gt 0 -and $u -gt 0 -and !$state.Running)
    $tips.SetToolTip($script:LabelResultadoFiltro,$script:LabelResultadoFiltro.Text)
    $tips.SetToolTip($script:LabelConcessaoAtual,$script:LabelConcessaoAtual.Text)
    foreach ($btn in $btnBuscarUsuario,$script:BtnExecutar,$script:BtnConfirmarSelecao) {
        Set-AccessFieldTheme $btn
    }
}
function Invoke-AccessAction([string]$Name) {
    if ($state.Running -or !$script:InicializacaoConcluida) {return}
    $state.Running=$true
    try {
        if ($Name -eq 'btnBuscarUsuario' -and !(Show-AccessEmail)) {return}
        if ($Name -eq 'BtnExecutar' -and (!$script:SelecoesProjetos.Count -or !$script:UsuariosSelecionados.Count)) {return}
        $connection.Text='Processando…'
        $panel.UseWaitCursor=$true
        $script:TreeProjetos.Enabled=$false
        & $script:Handlers[$Name]
        if ($Name -in 'btnBuscarUsuario','BtnRemoverUsuarioSelecionado','BtnImportarUsuarios') {Update-AccessChips}
        if ($Name -eq 'BtnLimparSelecoes' -and !$script:SelecoesProjetos.Count) {
            $script:AtualizandoCheckTree=$true
            try {
                foreach ($root in $script:TreeProjetos.Nodes) {
                    $root.Checked=$false
                    Marcar-FilhosNode -Node $root -Checked $false
                }
            } finally { $script:AtualizandoCheckTree=$false }
        }
    } finally {
        $state.Running=$false
        $panel.UseWaitCursor=$false
        $connection.Text='●  ProjectWise conectado'
        Atualizar-EstadoInterface
        Update-AccessMetrics
    }
}
function Close-AccessView {
    if ($script:Closed) {return}
    $script:Closed=$true
    $refresh.Stop()
    $refresh.Dispose()
    $tips.Dispose()
    foreach ($c in $textEmail,$script:ListaUsuariosSelecionados,$script:CheckModoLoteUsuarios,$labelUsuarioEncontrado,$script:ListaResumo) { $c.Dispose() }
    if ($script:LoginPW) {
        try { Encerrar-SessaoProjectWise -LoginPW $script:LoginPW }
        finally { $script:LoginPW=$null }
    }
}
function Start-AccessView {
    $state.Running=$true
    $panel.SuspendLayout()
    try {
        $script:ReadyForLayout=$true
        Set-AccessLayout
        Update-AccessChips
        Set-AccessTheme $state.Palette
        Atualizar-EstadoInterface
        Update-AccessMetrics
    } finally { $panel.ResumeLayout($true) }
    try {
        Inicializar-Aplicacao
        $connection.Text='●  ProjectWise conectado'
    } finally {
        $state.Running=$false
        Atualizar-EstadoInterface
        Update-AccessMetrics
    }
}
$script:Closed=$false
$script:ModoLoteUsuarios=$true
# Controles usados pelos eventos de busca e importação originais.
$textEmail=[Windows.Forms.TextBox]::new()
$textEmail.Multiline=$true
$script:ListaUsuariosSelecionados=[Windows.Forms.ListBox]::new()
$script:CheckModoLoteUsuarios=[Windows.Forms.CheckBox]::new()
$script:CheckModoLoteUsuarios.Checked=$true
$labelUsuarioEncontrado=[Windows.Forms.Label]::new()
$script:ListaResumo=[Windows.Forms.ListBox]::new()
$tips=[Windows.Forms.ToolTip]::new()
$refresh=[Windows.Forms.Timer]::new()
$refresh.Interval=140
$refresh.Add_Tick({Update-AccessMetrics})
$panel.AutoScroll=$true
$panel.AutoScrollMinSize=[Drawing.Size]::new(735,621)
$back=New-AccessField $panel Button '←   Rotinas' Text Page
$back.Add_Click({ if (!$state.Running) { & $state.ClosePanel } })
$bread=New-AccessField $panel Label '/   02   ·   Gerenciar acessos de projetos' Small Caption
$connection=New-AccessField $panel Label 'Conectando ao ProjectWise…' Small Caption
$connection.TextAlign='MiddleRight'
$heading=New-AccessField $panel Label 'Gerenciar acessos de projetos' Title Page
$intro=New-AccessField $panel Label 'Adicione usuários aos grupos e às listas dos projetos selecionados.' Text Caption
$users=New-AccessCard
$userTitle=New-AccessField $users Label '1   Usuários' Bold
$chips=New-AccessField $users FlowLayoutPanel ''
$chips.WrapContents=$false
$chips.AutoScroll=$true
$script:BtnImportarUsuarios=New-AccessAction $users BtnImportarUsuarios 'Importar planilha' Outline
$btnBuscarUsuario=New-AccessAction $users btnBuscarUsuario 'Adicionar usuário' Primary

$projects=New-AccessCard
$projectTitle=New-AccessField $projects Label '2   Projetos e acessos' Bold
$script:BtnImportarProjetosPerfis=New-AccessAction $projects BtnImportarProjetosPerfis 'Importar projetos'
$script:BtnLocalizarConcessao=New-AccessAction $projects BtnLocalizarConcessao 'Selecionar concessão' Outline
$script:LabelConcessaoAtual=New-AccessField $projects Label 'Concessão não selecionada' Text
$script:TextFiltroAcessos=New-AccessField $projects TextBox '' Text
$script:TextFiltroAcessos.AccessibleName='Filtrar projetos, grupos ou listas'
$script:BtnAplicarFiltro=New-AccessAction $projects BtnAplicarFiltro 'Filtrar' Outline
$script:BtnFiltroAvancado=New-AccessAction $projects BtnFiltroAvancado 'Filtro avançado' Outline
$script:BtnLimparFiltro=New-AccessAction $projects BtnLimparFiltro 'Limpar filtro'
$script:BtnSelecionarExibidos=New-AccessAction $projects BtnSelecionarExibidos 'Selecionar exibidos'
$script:LabelResultadoFiltro=New-AccessField $projects Label 'Projetos exibidos: 0' Small Muted
$script:TreeProjetos=New-AccessField $projects TreeView '' Text
$script:TreeProjetos.CheckBoxes=$true
$script:TreeProjetos.HideSelection=$false
$script:TreeProjetos.BorderStyle='None'
$script:TreeProjetos.ItemHeight=27
$script:TreeProjetos.ShowLines=$false
$script:TreeProjetos.ShowNodeToolTips=$true
$emptyTree=New-AccessField $projects Label '' Text Muted
$emptyTree.TextAlign='MiddleCenter'
$emptyTree.BringToFront()
$marked=New-AccessField $projects Label '' Small Muted
$script:BtnConfirmarSelecao=New-AccessAction $projects BtnConfirmarSelecao 'Confirmar seleções' Primary

$review=New-AccessCard
$summaryTitle=New-AccessField $review Label '3   Resumo confirmado' Bold
$metrics=@()
$legends=@()
foreach ($caption in 'Usuários','Projetos','Acessos') {
    $metrics+=New-AccessField $review Label '0' Brand Number
    $legends+=New-AccessField $review Label $caption Small Metric
}
$hint=New-AccessField $review Label '' Small Muted
$script:BtnResumo=New-AccessAction $review BtnResumo 'Ver resumo'
$script:BtnLimparSelecoes=New-AccessAction $review BtnLimparSelecoes 'Limpar seleções'
$script:BtnExecutar=New-AccessAction $review BtnExecutar 'Executar permissões' Primary
$log=New-AccessCard
$logTitle=New-AccessField $log Label 'Acompanhamento' Bold
$script:LogBox=New-AccessField $log TextBox ''
$script:LogBox.Multiline=$true
$script:LogBox.ReadOnly=$true
$script:LogBox.ScrollBars='Vertical'
$script:LogBox.BorderStyle='None'
$script:TreeProjetos.Add_AfterCheck($script:Handlers.TreeProjetos)
$script:TreeProjetos.Add_AfterCheck({
    if (!$script:AtualizandoCheckTree -and !$state.Running) {$refresh.Stop(); $refresh.Start()}
})
$script:TextFiltroAcessos.Add_KeyDown({
    param($sender,$e)
    if ($state.Running) {return}
    & $script:Handlers.TextFiltroAcessos $sender $e
    if ($e.KeyCode -eq 'Enter') {Update-AccessMetrics}
})
$panel.Add_Resize({Set-AccessLayout})
