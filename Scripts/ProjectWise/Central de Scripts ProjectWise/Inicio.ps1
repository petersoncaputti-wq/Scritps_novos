# Tela inicial WinForms. A paleta e as fontes internas das rotinas permanecem independentes.
$script:HomeFonts = @{}
foreach ($entry in @(@('Title',22),@('Brand',14),@('Bold',11),@('Text',10),@('Small',9),@('Meta',8.5),@('Code',12))) {
    $family = if ($entry[0] -in 'Title','Brand','Bold','Code') { 'Segoe UI Semibold' } else { 'Segoe UI' }
    $script:HomeFonts[$entry[0]] = [Drawing.Font]::new($family,[single]$entry[1])
}
$script:ModeFile = Join-Path $env:LOCALAPPDATA 'CentralProjectWise\tema.txt'
$script:Night = [string](Get-Content $script:ModeFile -Raw -ErrorAction SilentlyContinue) -match '^escuro'
function HomeColor($hex) { [Drawing.ColorTranslator]::FromHtml("#$hex") }
function Paint-Box($g,$color,$x,$y,$w,$h,$r,$edge=$null,$stroke=1) {
    if ($w -lt 1 -or $h -lt 1) { return }
    $path = New-TemaRetanguloArredondado ([Drawing.RectangleF]::new($x,$y,$w,$h)) $r
    $brush = [Drawing.SolidBrush]::new($color)
    $g.FillPath($brush,$path)
    if ($edge) {
        $pen = [Drawing.Pen]::new($edge,$stroke)
        $g.DrawPath($pen,$path)
        $pen.Dispose()
    }
    $brush.Dispose()
    $path.Dispose()
}
function Paint-Caption($g,$text,$font,$color,$x,$y,$width,$height,$flags='SingleLine,VerticalCenter,EndEllipsis') {
    if ($width -lt 1) { return }
    [Windows.Forms.TextRenderer]::DrawText($g,[string]$text,$font,[Drawing.Rectangle]::new($x,$y,$width,$height),$color,[Windows.Forms.TextFormatFlags]"NoPadding,NoPrefix,$flags")
}

$script:CardPaint = {
    param($ctl,$e)
    $g=$e.Graphics
    $g.SmoothingMode='AntiAlias'
    $p=$script:Palette
    $f=$script:HomeFonts
    $w=$ctl.Width
    $item=$ctl.Tag.Item
    $g.Clear($p.Bg)
    $edge=if ($ctl.Tag.Selecionado -or $ctl.Tag.Hover) {$p.Accent} else {$p.Line}
    Paint-Box $g $p.Card 2 2 ($w-4) ($ctl.Height-4) 14 $edge (1+[int]$ctl.Tag.Selecionado)
    $pair=$p.Icons[$item.categoria]
    if (!$pair) { $pair=$p.Icons['Usuários'] }
    Paint-Box $g $pair[0] 18 15 35 35 10
    $glyph=[char][Convert]::ToInt32($item.icone,16)
    Paint-Caption $g $glyph $script:Fontes.IconeBotao $pair[1] 18 15 35 35 'HorizontalCenter,VerticalCenter,SingleLine'
    $space=if ($item.risco -eq 'critico') { 182 } else { 119 }
    Paint-Caption $g "$(Get-RoutineNumber $item)   ·   $($item.categoria)" $f.Meta $p.Muted 64 14 ($w-$space) 36
    if ($item.risco -eq 'critico') {
        [void](Draw-TemaSelo -G $g -Texto 'Crítica' -Fonte $f.Meta -X ($w-111) -Y 22 -Fundo $p.Pink -Cor $p.Alert -Ponto)
    }
    Paint-Caption $g ([char]0xE72A) $script:Fontes.IconeBusca $p.Muted ($w-34) 16 22 35
    Paint-Caption $g $item.nome $f.Bold $p.Ink 18 55 ($w-34) 25
    Paint-Caption $g $item.descricao $f.Small $p.Muted 18 84 ($w-36) 52 'WordBreak,EndEllipsis'
}
$script:PillPaint = {
    param($ctl,$e)
    $p=$script:Palette
    $active=$ctl.Tag.Categoria -eq $script:CategoriaAtual
    $color=if ($active -or $ctl.Tag.Hover) {$p.Accent} else {$p.Muted}
    Paint-Caption $e.Graphics $ctl.Tag.Texto $script:HomeFonts.Small $color 0 0 $ctl.Width 29 'SingleLine,HorizontalCenter,VerticalCenter,EndEllipsis'
    if ($active) { Paint-Box $e.Graphics $color 4 30 ($ctl.Width-8) 2 1 }
}
function Resize-HomeTabs {
    $room=$filters.ClientSize.Width-48
    if ($room -le 0) {return}
    $total=0
    foreach ($pill in $script:CategoryPills) {
        $pill.Tag.Base=[Windows.Forms.TextRenderer]::MeasureText($pill.Tag.Texto,$script:HomeFonts.Small).Width+20
        $total+=$pill.Tag.Base
    }
    $filters.SuspendLayout()
    foreach ($pill in $script:CategoryPills) {
        $pill.Margin=[Windows.Forms.Padding]::Empty
        $pill.Width=[Math]::Floor($pill.Tag.Base*[math]::Min(1.0,$room/[double]$total))
    }
    $filters.ResumeLayout()
}
function Open-ProjectWiseApp([string]$name) {
    try {
        $file=if ($name -eq 'Explorer') {'pwc.exe'} else {'pwadmin2.msc'}
        foreach ($root in @(${env:ProgramFiles(x86)},$env:ProgramFiles)) {
            if (!$root) {continue}
            $path=Join-Path $root "Bentley\ProjectWise\bin\$file"
            if (Test-Path -LiteralPath $path -PathType Leaf) {
                if ($name -eq 'Explorer') { Start-Process -FilePath $path }
                else {
                    $mmc=Join-Path $env:windir 'System32\mmc.exe'
                    Start-Process -FilePath $mmc -ArgumentList ('"{0}" /32' -f $path)
                }
                return
            }
        }
        $shortcut=Get-ChildItem ([Environment]::GetFolderPath('CommonPrograms')) -Filter "ProjectWise $name.lnk" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if (!$shortcut) { throw "ProjectWise $name não encontrado neste computador." }
        Start-Process -FilePath $shortcut.FullName
    } catch { Show-Message -Text $_.Exception.Message -Icon Error }
}
function New-HomeField($parent,$kind,$caption,$x,$y,$w,$h,$font='Text') {
    $obj=New-Object "Windows.Forms.$kind"
    $obj.SetBounds($x,$y,$w,$h)
    $obj.Text=$caption
    $obj.Font=$script:HomeFonts[$font]
    if ($kind -eq 'Button') {
        $obj.Cursor='Hand'
        $obj.FlatStyle='Flat'
        $obj.FlatAppearance.BorderSize=0
    }
    if ($kind -eq 'Label') { $obj.TextAlign='MiddleLeft' }
    $parent.Controls.Add($obj)
    return $obj
}
function Switch-HomePage([bool]$settings) {
    if ($script:ActivePanel -and $script:ActivePanel.Name -in 'CriarUsuariosLote','GerenciarAcessos') {
        $currentView=$script:ActivePanel.Tag
        if ($currentView.Running) {
            Show-Message -Text 'Aguarde o fim da operação antes de sair da rotina.' -Icon Warning
            return
        }
        & $currentView.ClosePanel
    }
    $script:Prefs.Visible=$settings
    $layout.Visible=!$settings
    if (!$settings) {
        $script:CategoriaAtual=''
        $script:SelectedScript=$null
        $script:SearchBox.Clear()
        Update-ScriptList
        Resize-HomeTabs
        $filters.Invalidate($true)
    }
    $script:Sidebar.Invalidate($true)
}
function Switch-HomeTheme {
    $script:Night=!$script:Night
    Set-HomeColors
    try {
        [void][IO.Directory]::CreateDirectory((Split-Path $script:ModeFile))
        $value=if ($script:Night) {'escuro'} else {'claro'}
        [IO.File]::WriteAllText($script:ModeFile,$value)
    } catch { Show-Message -Text 'Não foi possível salvar a preferência de tema.' -Icon Warning }
}
function New-HomeNavigation {
    # A tela inicial ocupa um só controle no formulário. Os painéis internos
    # continuam recebendo toda a área útil ao chamar BringToFront().
    $shell=New-HomeField $form Panel '' 0 0 1040 600
    $shell.Dock='Fill'
    $script:HomeHost=New-HomeField $shell Panel '' 0 0 800 600
    $script:HomeHost.Dock='Fill'
    $script:Sidebar=New-HomeField $shell Panel '' 0 0 248 600
    $side=$script:Sidebar
    $side.Dock='Left'
    Enable-TemaBufferDuplo $side
    $side.Add_Resize({$this.Invalidate()})
    $side.Add_Paint({
        param($ctl,$e)
        $g=$e.Graphics
        $g.SmoothingMode='AntiAlias'
        $f=$script:HomeFonts
        $lime=HomeColor bcf48f
        Paint-Box $g $lime 20 24 38 38 10
        Paint-Caption $g '</>' $f.Code $ctl.BackColor 24 24 34 38
        Paint-Caption $g 'Central de Scripts' $f.Brand ([Drawing.Color]::White) 68 22 179 42
        Paint-Caption $g 'CENTRAL' $f.Meta (HomeColor 9bc9bd) 25 96 180 24
        Paint-Caption $g 'APLICATIVOS' $f.Meta (HomeColor 9bc9bd) 25 236 180 24
        for ($i=0;$i -lt 22;$i++) {
            $pen=[Drawing.Pen]::new([Drawing.Color]::FromArgb((40+$i*3),$lime),1)
            $y=$ctl.Height-117
            $g.DrawBezier($pen,-10,($y-$i),90,($y+15),135,($y-145+$i*5),260,($y-90+$i*3))
            $pen.Dispose()
        }
    })
    $entries=@(
        @('Rotinas',0xE80A,126,'list'),
        @('Configurações',0xE713,174,'settings'),
        @('ProjectWise Explorer',0xE8B7,266,'Explorer'),
        @('ProjectWise Administrator',0xEA18,314,'Administrator'),
        @('Modo escuro',0xE708,500,'theme')
    )
    foreach ($entry in $entries) {
        $btn=New-HomeField $side Button '' 12 $entry[2] 224 44
        $btn.AccessibleName=$entry[0]
        $btn.Tag=$entry
        $btn.Add_Click({
            switch ($this.Tag[3]) {
                'list' {Switch-HomePage $false}
                'settings' {Switch-HomePage $true}
                'theme' {Switch-HomeTheme}
                default {Open-ProjectWiseApp $this.Tag[3]}
            }
        })
        $btn.Add_MouseEnter({$this.Invalidate()})
        $btn.Add_MouseLeave({$this.Invalidate()})
        $btn.Add_Paint({
            param($ctl,$e)
            $g=$e.Graphics
            $g.SmoothingMode='AntiAlias'
            $g.Clear($ctl.Parent.BackColor)
            $id=$ctl.Tag[3]
            $active=if ($script:Prefs.Visible) {'settings'} else {'list'}
            $color=HomeColor e4f4ef
            if ($id -eq $active -or $ctl.ClientRectangle.Contains($ctl.PointToClient([Windows.Forms.Cursor]::Position)) -or $ctl.Focused) {
                Paint-Box $g (HomeColor 24594f) 0 0 224 44 9
                $color=HomeColor c3ffa0
            }
            Paint-Caption $g ([char]$ctl.Tag[1]) $script:Fontes.IconeBotao $color 10 0 24 44
            Paint-Caption $g $ctl.Tag[0] $script:HomeFonts.Small $color 35 0 162 44
            if ($id -eq 'theme') {
                $bg=if ($script:Night) {HomeColor bcf48f} else {HomeColor 517a72}
                Paint-Box $g $bg 174 12 37 20 10
                Paint-Box $g ([Drawing.Color]::White) (177+17*[int]$script:Night) 15 14 14 7
            } elseif ($id -ne 'settings') {
                $mark=if ($id -eq 'list') {$script:Catalog.Count} else {'↗'}
                Paint-Caption $g $mark $script:HomeFonts.Small $color 199 0 25 44
            }
        })
        if ($entry[3] -eq 'theme') { $btn.Anchor='Left,Bottom' }
    }
    $script:EnvLabel=New-HomeField $side Label 'Verificando ambiente...' 24 552 220 42 'Small'
    $script:EnvLabel.Anchor='Left,Bottom'
    $script:EnvLabel.ForeColor=[Drawing.Color]::PaleGreen
}
function New-HomeHeader {
    $script:header=New-HomeField $layout Panel '' 0 0 800 104
    $layout.SetCellPosition($header,[Windows.Forms.TableLayoutPanelCellPosition]::new(0,0))
    $header.Dock='Fill'
    $header.Margin=[Windows.Forms.Padding]::Empty
    Enable-TemaBufferDuplo $header
    $header.Add_Paint({
        param($ctl,$e)
        $p=$script:Palette
        $f=$script:HomeFonts
        Paint-Caption $e.Graphics 'ProjectWise     /     Engenharia' $f.Small $p.Muted 24 10 300 30
        $identity = $script:pwStatus.Text -split ' • ',2
        if ($identity.Count -eq 2 -and $identity[0] -like 'IMS verificado*') {
            $parts = $identity[1].Trim() -split '\s+'
            $letters = $parts[0].Substring(0,1)
            if ($parts.Count -gt 1) { $letters += $parts[-1].Substring(0,1) }
            $pair = $p.Icons['Usuários']
            Paint-Box $e.Graphics $pair[0] ($ctl.Width-256) 7 35 35 18
            Paint-Caption $e.Graphics $letters.ToUpperInvariant() $f.Small $pair[1] ($ctl.Width-256) 7 35 35 'HorizontalCenter,VerticalCenter,SingleLine'
            Paint-Caption $e.Graphics $identity[1] $f.Text $p.Ink ($ctl.Width-211) 5 194 20
            Paint-Caption $e.Graphics $identity[0] $f.Meta $p.Muted ($ctl.Width-211) 24 194 17
        } else {
            Paint-Caption $e.Graphics $script:pwStatus.Text $f.Small $script:pwStatus.ForeColor ($ctl.Width-366) 9 344 31 'Right,SingleLine,VerticalCenter,EndEllipsis'
        }
        Paint-Caption $e.Graphics 'Rotinas' $f.Title $p.Ink 22 46 126 49
        Paint-Caption $e.Graphics "($($ctl.Tag))" $f.Text $p.Muted 142 56 65 35
        Paint-Box $e.Graphics $p.Card ($ctl.Width-365) 50 343 41 10 $p.Line
        Paint-Caption $e.Graphics ([char]0xE721) $script:Fontes.IconeBusca $p.Muted ($ctl.Width-351) 51 24 40
        Paint-Caption $e.Graphics 'Ctrl F' $f.Meta $p.Muted ($ctl.Width-68) 51 44 40
    })
    $script:SearchBox=New-HomeField $header TextBox '' 475 60 250 24
    $script:SearchBox.BorderStyle='None'
    $script:SearchBox.AccessibleName='Buscar rotina por nome ou número'
    $script:SearchHint=New-HomeField $header Label $script:SearchBox.AccessibleName 475 58 248 24 'Text'
    $script:SearchHint.Cursor='IBeam'
    $script:SearchHint.BringToFront()
    $script:SearchHint.Add_Click({[void]$script:SearchBox.Focus()})
    $script:SearchBox.Add_GotFocus({$script:SearchHint.Visible=$false})
    $script:SearchBox.Add_LostFocus({$script:SearchHint.Visible=!$this.Text})
    $script:SearchBox.Add_TextChanged({$script:SearchHint.Visible=(!$this.Text -and !$this.Focused)})
    $script:SearchBox.Left=$header.Width-325
    $script:SearchHint.Left=$script:SearchBox.Left
    $header.Add_Resize({
        $script:SearchBox.Left=$this.Width-325
        $script:SearchHint.Left=$script:SearchBox.Left
        $this.Invalidate()
    })
    $script:filters=New-HomeField $layout FlowLayoutPanel '' 0 0 800 44
    $layout.SetCellPosition($filters,[Windows.Forms.TableLayoutPanelCellPosition]::new(0,1))
    $filters.Dock='Fill'
    $filters.Margin=[Windows.Forms.Padding]::Empty
    $filters.Padding=[Windows.Forms.Padding]::new(17,1,0,0)
    $filters.WrapContents=$false
}
function New-HomePreferences {
    $script:Prefs=New-HomeField $script:HomeHost Panel '' 0 0 800 580
    $panel=$script:Prefs
    $panel.Visible=$false
    $panel.Dock='Fill'
    $panel.AutoScroll=$true
    $panel.BringToFront()
    $null=New-HomeField $panel Label 'Configurações' 27 26 550 50 'Title'
    $script:SaveStatus=New-HomeField $panel Label '' 30 78 620 26 'Small'
    $script:SettingsCards=@()
    foreach ($spec in @(@('ProjectWise Desktop',110,205),@('Bentley Web e PWDM',333,108),@('Aparência',459,106))) {
        $box=New-HomeField $panel Panel '' 28 $spec[1] 710 $spec[2]
        $box.Add_Paint({
            param($ctl,$e)
            $e.Graphics.SmoothingMode='AntiAlias'
            Paint-Box $e.Graphics $script:Palette.Card 1 1 ($ctl.Width-2) ($ctl.Height-2) 14 $script:Palette.Line
        })
        $null=New-HomeField $box Label $spec[0] 22 20 420 28 'Bold'
        $script:SettingsCards+=$box
    }
    $desktop,$browser,$appearance=$script:SettingsCards
    $null=New-HomeField $desktop Label 'As rotinas 08 e 09 usam a autenticação dos próprios scripts.' 22 49 660 21 'Small'
    $null=New-HomeField $desktop Label 'Fonte de dados' 22 77 360 22 'Small'
    $script:HomeDS=New-HomeField $desktop TextBox $env:PW_CENTRAL_DS 22 102 378 28 'Small'
    $null=New-HomeField $desktop Label 'Método de autenticação' 419 77 266 22 'Small'
    $script:HomeMode=New-HomeField $desktop ComboBox '' 419 102 266 28 'Small'
    $script:HomeMode.DropDownStyle='DropDownList'
    $script:HomeMode.Items.AddRange(@('Bentley IMS automático','Login manual'))
    $script:HomeMode.SelectedIndex=[int]($env:PW_CENTRAL_MODE -eq 'Manual')
    $save=New-HomeField $desktop Button 'Salvar e verificar' 516 148 169 37
    $null=New-HomeField $browser Label 'Conta de acesso pelo navegador para as rotinas 03 e 04.' 22 50 475 32 'Small'
    $web=New-HomeField $browser Button 'Gerenciar conta' 516 35 169 37
    $null=New-HomeField $appearance Label 'O tema da Central fica salvo no seu perfil do Windows.' 22 50 475 32 'Small'
    $script:ThemeButton=New-HomeField $appearance Button '' 516 35 169 37
    $script:ThemeButton.Add_Click({Switch-HomeTheme})
    $script:ProbeInfo=New-HomeField $desktop Label '' 22 144 480 46 'Small'
    $script:HomeMode.FlatStyle='Flat'
    $script:HomeMode.Add_SelectedIndexChanged({$script:SaveStatus.Text='Alterações ainda não salvas.'})
    $script:HomeDS.Add_TextChanged({$script:SaveStatus.Text='Alterações ainda não salvas.'})
    Connect-HomePreferences -web $web -save $save
}
function Set-HomeColors {
    $script:Palette=@{}
    $p=$script:Palette
    $colors=@{Bg='f3f6f7 0e171e';Card='ffffff 182530';Ink='152e35 f1f7fa';Muted='526873 abbbc6';Line='dce6e6 304451';Accent='087452 aef5c9';Alert='b74433 ffb5a7';Pink='fff0ec 432c30';Side='073d36 0a302e'}
    $index=[int]$script:Night
    foreach ($key in $colors.Keys) { $p[$key]=HomeColor ($colors[$key].Split(' ')[$index]) }
    $p.Icons=@{}
    $pairs=@{'Usuários'='def4e9 087651 1b4039 9dedc0';'Documentos'='e6efff 3268b9 233853 a3c8fc';'PW Web / PWDM'='def5f8 167681 173c46 80dbe6';'Projetos e acessos'='f0eaff 7554bc 372f50 c7b3fb';'Rotinas do servidor'='fff0db a75c14 40372a ffd397'}
    foreach ($key in $pairs.Keys) {
        $c=$pairs[$key].Split(' ')
        $p.Icons[$key]=@((HomeColor $c[($index*2)]),(HomeColor $c[($index*2+1)]))
    }
    $script:Sidebar.BackColor=$p.Side
    foreach ($control in @($layout,$header,$filters,$cardsHost,$script:CardsPanel,$script:Prefs,$statusStrip)) { $control.BackColor=$p.Bg }
    $script:Prefs.ForeColor=$p.Ink
    $script:SearchHint.BackColor=$p.Card
    $script:SearchHint.ForeColor=$p.Muted
    $script:SearchBox.BackColor=$p.Card
    $script:SearchBox.ForeColor=$p.Ink
    $script:EmptyLabel.ForeColor=$p.Muted
    $actionBar.BackColor=$p.Card
    $script:DetailTitle.ForeColor=$p.Ink
    $script:DetailInfo.ForeColor=$p.Muted
    $script:StatusLabel.ForeColor=$p.Muted
    $script:pwStatus.ForeColor=if ($script:pwStatus.Text -like '*não confirmado*') {$p.Alert} else {$p.Accent}
    $script:ProbeInfo.ForeColor=$p.Muted
    $script:ThemeButton.Text=if ($script:Night) {'Usar modo claro'} else {'Usar modo escuro'}
    foreach ($box in $script:SettingsCards) {
        foreach ($child in $box.Controls) {
            if ($child -is [Windows.Forms.Button]) { Set-TemaBotao $child Principal }
            else { $child.BackColor=$p.Card; $child.ForeColor=$p.Ink }
        }
    }
    foreach ($btn in @($script:MoreButton,$script:LogsButton)) {
        $btn.BackColor=$p.Card
        $btn.ForeColor=$p.Ink
        $btn.FlatAppearance.BorderColor=$p.Line
        $btn.FlatAppearance.MouseOverBackColor=$p.Line
    }
    $script:Sidebar.Invalidate($true)
    if ($script:ActivePanel -and $script:ActivePanel.Name -in 'CriarUsuariosLote','GerenciarAcessos') {
        & $script:ActivePanel.Tag.ApplyTheme $p
    }
    $script:HomeHost.Invalidate($true)
}
