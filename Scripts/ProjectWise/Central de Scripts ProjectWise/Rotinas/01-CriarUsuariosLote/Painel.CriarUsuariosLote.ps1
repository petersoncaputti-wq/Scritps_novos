function New-CriarUsuariosLotePanel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Windows.Forms.Control]$Parent,
        [Parameter(Mandatory)][string]$CentralRoot,
        [Parameter(Mandatory)][scriptblock]$OnBack
    )

    $workerScript = Join-Path $CentralRoot 'Rotinas\01-CriarUsuariosLote\CriarUsuariosLote.Integrado.ps1'
    $legacyScript = [System.IO.Path]::GetFullPath((Join-Path $CentralRoot '..\ExecucaoManualUsuario\03 - Criar Usuarios ProjectWise em Lote.ps1'))
    # Ocupa apenas a área à direita do menu da Central.
    $panel = New-Object Windows.Forms.Panel
    $panel.Dock = 'Fill'
    $panel.Size = [Drawing.Size]::new(1000,700)
    $panel.SuspendLayout()
    $panel.AutoScroll = $true
    $panel.AutoScrollMinSize = [Drawing.Size]::new(720,565)
    $panel.Name = 'CriarUsuariosLote'
    $backButton = New-HomeField $panel Button '←   Rotinas' 18 9 94 32
    $crumb = New-HomeField $panel Label '/    01   ·   Criar usuários em lote' 119 9 255 32 'Small'
    $identity = New-HomeField $panel Label $script:pwStatus.Text 388 9 587 32 'Small'
    $identity.Anchor = 'Top,Left,Right'
    $identity.AutoEllipsis = $true
    $identity.TextAlign = 'MiddleRight'
    $title = New-HomeField $panel Label 'Criar usuários em lote' 23 44 680 42 'Title'
    $subtitle = New-HomeField $panel Label 'Cadastre usuários Bentley IMS no ProjectWise a partir de uma planilha.' 25 87 680 24
    $inputGroup = New-HomeField $panel Panel '' 24 126 952 166
    $inputGroup.Anchor = 'Top,Left,Right'
    $fileTitle = New-HomeField $inputGroup Label 'Planilha de usuários' 20 11 325 28 'Bold'
    $formats = New-HomeField $inputGroup Label 'XLSX, XLSM ou CSV' 741 11 190 28 'Small'
    $formats.Anchor = 'Right,Top'
    $formats.TextAlign = 'MiddleRight'
    $fileArea = New-HomeField $inputGroup Panel '' 20 48 912 67
    $fileArea.Anchor = 'Left,Right,Top'
    $fileIcon = New-HomeField $fileArea Label ([char]0xE8A5) 14 12 39 42
    $fileIcon.Font = $script:Fontes.Icone
    $fileName = New-HomeField $fileArea Label 'Selecione uma planilha para começar' 62 9 591 27 'Bold'
    $fileBox = New-HomeField $fileArea Label '' 62 36 591 22 'Small'
    foreach ($field in @($fileName,$fileBox)) {
        $field.Anchor = 'Top,Left,Right'
        $field.AutoEllipsis = $true
    }
    $remove = New-HomeField $fileArea Button '×' 674 14 38 38 'Brand'
    $remove.AccessibleName = 'Remover planilha'
    $remove.Visible = $false
    $fileButton = New-HomeField $fileArea Button 'Selecionar arquivo' 729 14 164 38
    $remove.Anchor = $fileButton.Anchor = 'Right,Top'
    $policy = New-HomeField $inputGroup Label 'Cadastros existentes serão preservados. Apenas os grupos e listas indicados na planilha serão adicionados, sem duplicar acessos.' 20 118 906 43 'Small'
    $policy.Anchor = 'Top,Left,Right'
    $statusLabel = New-HomeField $panel Label 'Aguardando planilha' 26 301 577 42 'Small'
    $statusLabel.AutoEllipsis = $true
    $statusLabel.Anchor = 'Top,Left,Right'
    $cancelButton = New-HomeField $panel Button 'Cancelar execução' 620 305 168 38
    $cancelButton.Visible = $false
    $runButton = New-HomeField $panel Button 'Criar usuários' 802 303 174 42 'Bold'
    $runButton.Enabled = $false
    $runButton.Add_EnabledChanged({
        $this.BackColor=if ($this.Enabled) {[Drawing.Color]::FromArgb(8,117,84)} else {[Drawing.Color]::Gainsboro}
    })
    $runButton.Anchor = $cancelButton.Anchor = 'Right,Top'
    $track = New-HomeField $panel Panel '' 24 357 952 289
    $track.Anchor = 'Top,Bottom,Left,Right'
    $logButton = New-HomeField $track Button 'Acompanhamento' 15 8 157 39
    $tableButton = New-HomeField $track Button 'Resultado por usuário' 181 8 186 39
    $pending = New-HomeField $track Button 'Só pendências' 658 9 138 36 'Small'
    $export = New-HomeField $track Button 'Exportar lista' 806 9 130 36 'Small'
    $pending.Anchor = $export.Anchor = 'Top,Right'
    $pending.Visible = $export.Visible = $false
    $progress = New-HomeField $track ProgressBar '' 15 49 921 4
    $progress.Style = 'Marquee'
    $progress.MarqueeAnimationSpeed = 0
    $progress.Visible = $false
    $progress.Anchor = 'Top,Left,Right'
    $logBox = New-HomeField $track RichTextBox '' 22 65 907 206 'Text'
    $logBox.ReadOnly = $true
    $logBox.DetectUrls = $false
    $logBox.BorderStyle = 'None'
    $logBox.Anchor = 'Top,Bottom,Left,Right'
    $resultLayout = New-HomeField $track Panel '' 15 55 922 216
    $resultLayout.Anchor = 'Top,Bottom,Left,Right'
    $resultLayout.Visible = $false
    $resultSummary = New-HomeField $resultLayout Label 'O resumo será exibido depois da execução.' 7 0 906 36 'Small'
    $resultSummary.Anchor = 'Top,Left,Right'
    $resultGrid = New-HomeField $resultLayout DataGridView '' 0 37 922 179 'Small'
    $resultGrid.Anchor = 'Top,Bottom,Left,Right'
    $resultGrid.BorderStyle = 'None'
    $resultGrid.ReadOnly = $true
    $resultGrid.AllowUserToAddRows = $false
    $resultGrid.AllowUserToDeleteRows = $false
    $resultGrid.AllowUserToResizeRows = $false
    $resultGrid.RowHeadersVisible = $false
    $resultGrid.SelectionMode = 'FullRowSelect'
    $resultGrid.AutoGenerateColumns = $false
    $resultGrid.EnableHeadersVisualStyles = $false
    $resultGrid.ColumnHeadersHeight = 33
    $resultGrid.RowTemplate.Height = 34
    $resultGrid.CellBorderStyle = 'SingleHorizontal'
    $resultGrid.ColumnHeadersBorderStyle = 'None'
    $resultGrid.DefaultCellStyle.Padding = [Windows.Forms.Padding]::new(4,0,3,0)
    foreach ($spec in @(
        @('Linha','Linha',54),@('Usuário','UserName',126),@('E-mail','Email',188),
        @('Status','Status',90),@('Ação','Acao',103),@('Mensagem','Mensagem',170),@('Acessos','Acessos',185)
    )) {
        $column = [Windows.Forms.DataGridViewTextBoxColumn]::new()
        $column.HeaderText = $spec[0]
        $column.DataPropertyName = $spec[1]
        $column.MinimumWidth = $spec[2]
        $column.AutoSizeMode = 'Fill'
        $column.FillWeight = $spec[2]
        [void]$resultGrid.Columns.Add($column)
    }
    $openOutputButton = New-HomeField $panel Button 'Abrir última exportação' 24 655 187 34 'Small'
    $openOutputButton.Enabled = $false
    $openOutputButton.Visible = $false
    $legacyButton = New-HomeField $panel Button 'Abrir versão original' 218 655 166 34 'Small'
    $openOutputButton.Anchor = $legacyButton.Anchor = 'Left,Bottom'
    foreach ($box in @($inputGroup,$track,$fileArea)) {
        Enable-TemaBufferDuplo $box
        $box.Add_Resize({$this.Invalidate()})
        $box.Add_Paint({
            param($ctl,$e)
            $g=$e.Graphics
            $g.SmoothingMode='AntiAlias'
            $p=$script:Palette
            $fill=if ($ctl.Name -eq 'ArquivoLote') { $p.Icons['Usuários'][0] } else { $p.Card }
            Paint-Box $g $fill 1 1 ($ctl.Width-2) ($ctl.Height-2) 13 $p.Line
        })
    }
    $fileArea.Name = 'ArquivoLote'
    $state = [pscustomobject]@{
        Process     = $null
        Finished    = $false
        Cancelled   = $false
        StartedAt   = $null
        ReportPath  = $null
        LogPath     = $null
        LogLinesRead = 0
        ShowCompletionDialog = $true
        ExportPath  = $null
        ExportAction = $null
    }
    $panel.Tag = $state
    $state | Add-Member -NotePropertyMembers @{
        Rows=@(); OnlyPending=$false; Table=$false; Running=$false
        Theme=$script:Palette; ApplyTheme=$null; ClosePanel=$OnBack
    }
    $refreshTabs = {
        $p=$state.Theme
        $logBox.Visible=!$state.Table
        $resultLayout.Visible=$state.Table
        $pending.Visible=$export.Visible=($state.Table -and $state.Rows.Count -gt 0 -and !$state.Running)
        $logButton.BackColor=if ($state.Table) {$p.Card} else {$p.Icons['Usuários'][0]}
        $tableButton.BackColor=if ($state.Table) {$p.Icons['Usuários'][0]} else {$p.Card}
        $logButton.ForeColor=if ($state.Table) {$p.Muted} else {$p.Accent}
        $tableButton.ForeColor=if ($state.Table) {$p.Accent} else {$p.Muted}
    }.GetNewClosure()
    $logButton.Add_Click({$state.Table=$false; & $refreshTabs}.GetNewClosure())
    $tableButton.Add_Click({$state.Table=$true; & $refreshTabs}.GetNewClosure())
    $refreshRows = {
        $visibleRows = if ($state.OnlyPending) {
            $state.Rows | Where-Object { $_.Status -in 'ERRO','INVALIDO' -or $_.Acessos -match ': erro -' }
        } else { $state.Rows }
        $resultGrid.DataSource=$null
        $resultGrid.DataSource=[Collections.ArrayList]@($visibleRows | Where-Object {$_})
        $pending.Enabled=@($state.Rows | Where-Object { $_.Status -in 'ERRO','INVALIDO' -or $_.Acessos -match ': erro -' }).Count -gt 0
        $pending.Text=if ($state.OnlyPending) {'Ver todos'} else {'Só pendências'}
    }.GetNewClosure()
    $pending.Add_Click({$state.OnlyPending=!$state.OnlyPending; & $refreshRows}.GetNewClosure())
    $resultGrid.Add_CellFormatting({
        param($sender,$e)
        if ($e.ColumnIndex -eq 3 -and $e.RowIndex -ge 0) {
            $row=$sender.Rows[$e.RowIndex].DataBoundItem
            $errorRow=$row.Status -in 'INVALIDO','ERRO' -or $row.Acessos -match ': erro -'
            $e.CellStyle.ForeColor=if ($errorRow) {$state.Theme.Alert} else {$state.Theme.Accent}
            if ($row.Acessos -match ': erro -') { $e.Value='Pendência'; $e.FormattingApplied=$true }
        }
    }.GetNewClosure())
    $state.ApplyTheme = {
        param($p)
        $state.Theme=$p
        $panel.BackColor=$p.Bg
        $panel.ForeColor=$p.Ink
        $inputGroup.BackColor=$track.BackColor=$p.Bg
        $fileArea.BackColor=$p.Card
        foreach ($c in @($fileTitle,$formats,$policy,$resultLayout,$logBox,$fileButton,$pending,$export)) { $c.BackColor=$p.Card }
        foreach ($c in @($fileName,$fileBox,$fileIcon,$remove)) { $c.BackColor=$p.Icons['Usuários'][0] }
        foreach ($c in @($formats,$policy,$crumb,$identity,$subtitle,$fileBox,$statusLabel,$resultSummary)) { $c.ForeColor=$p.Muted }
        foreach ($c in @($backButton,$fileIcon,$remove,$pending,$export,$fileButton)) { $c.ForeColor=$p.Accent }
        foreach ($c in @($fileButton,$remove,$backButton,$legacyButton,$openOutputButton,$pending,$export,$logButton,$tableButton,$cancelButton)) {
            $c.FlatAppearance.MouseOverBackColor=$p.Line
            $c.FlatAppearance.MouseDownBackColor=$p.Icons['Usuários'][0]
        }
        $cancelButton.ForeColor=$p.Alert
        $fileButton.FlatAppearance.BorderColor=$p.Line
        $fileButton.FlatAppearance.BorderSize=1
        $runButton.BackColor=if ($runButton.Enabled) {[Drawing.Color]::FromArgb(8,117,84)} else {[Drawing.Color]::Gainsboro}
        $runButton.ForeColor=[Drawing.Color]::White
        $resultGrid.BackgroundColor=$p.Card
        $resultGrid.GridColor=$p.Line
        foreach ($style in @($resultGrid.DefaultCellStyle,$resultGrid.ColumnHeadersDefaultCellStyle)) {
            $style.BackColor=$p.Card
            $style.ForeColor=$p.Ink
            $style.SelectionBackColor=$p.Icons['Usuários'][0]
            $style.SelectionForeColor=$p.Ink
        }
        $resultGrid.ColumnHeadersDefaultCellStyle.BackColor=$p.Bg
        $logBox.SelectAll()
        $logBox.SelectionColor=$p.Ink
        $logBox.Select($logBox.TextLength,0)
        & $refreshTabs
        $panel.Invalidate($true)
    }.GetNewClosure()
    & $state.ApplyTheme $script:Palette
    $onIdentity = { $identity.Text=$this.Text }.GetNewClosure()
    $probe=$script:pwStatus
    $probe.Add_TextChanged($onIdentity)
    $panel.Add_Disposed({$probe.Remove_TextChanged($onIdentity)}.GetNewClosure())
    $fileBox.Name = 'ArquivoSelecionado'
    $fileBox.Add_TextChanged({
        $hasFile=![string]::IsNullOrWhiteSpace($fileBox.Text)
        $fileName.Text=if ($hasFile) {[IO.Path]::GetFileName($fileBox.Text)} else {'Selecione uma planilha para começar'}
        $fileButton.Text=if ($hasFile) {'Trocar arquivo'} else {'Selecionar arquivo'}
        $remove.Visible=$hasFile
        $runButton.Enabled=$hasFile -and !$state.Running
        $statusLabel.Text=if ($hasFile) {'Planilha selecionada. Revise o arquivo antes de confirmar.'} else {'Aguardando planilha'}
        $state.Rows=@()
        $state.ReportPath=$null
        $state.Table=$false
        $resultGrid.DataSource=$null
        $resultSummary.Text='O resumo será exibido depois da execução.'
        $logBox.Clear()
        $logBox.SelectionColor=$state.Theme.Accent
        $logBox.AppendText($statusLabel.Text)
        & $refreshTabs
    }.GetNewClosure())
    $remove.Add_Click({$fileBox.Text=''}.GetNewClosure())


    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 150

    $appendLine = {
        param([string]$Line, [System.Drawing.Color]$Color)
        if ([string]::IsNullOrWhiteSpace($Line)) { return }
        $corClara = switch ($Color.Name) {
            'LightGreen' { $state.Theme.Accent }
            'Salmon' { $state.Theme.Alert }
            'Khaki' { $state.Theme.Alert }
            'LightSkyBlue' { $state.Theme.Accent }
            default { $state.Theme.Ink }
        }
        $logBox.SelectionStart = $logBox.TextLength
        $logBox.SelectionColor = $corClara
        $logBox.AppendText($Line + [Environment]::NewLine)
        $logBox.SelectionStart = $logBox.TextLength
        $logBox.ScrollToCaret()
    }.GetNewClosure()

    $setRunning = {
        param([bool]$Running)
        $state.Running = $Running
        $runButton.Enabled = !$Running -and [bool]$fileBox.Text
        $fileButton.Enabled = $remove.Enabled = !$Running
        $cancelButton.Visible = $progress.Visible = $Running
        & $refreshTabs
        $legacyButton.Enabled = -not $Running
        $openOutputButton.Enabled = (-not $Running -and -not [string]::IsNullOrWhiteSpace($state.ExportPath))
        $cancelButton.Enabled = $Running
        $backButton.Enabled = -not $Running
        $progress.MarqueeAnimationSpeed = if ($Running) { 30 } else { 0 }
    }.GetNewClosure()

    $quoteArgument = {
        param([string]$Value)
        return '"' + $Value.Replace('"', '\"') + '"'
    }

    $writeCentralLog = {
        param([string]$Message)
        if (Get-Command Write-ExecutorLog -ErrorAction SilentlyContinue) {
            Write-ExecutorLog $Message
        }
    }.GetNewClosure()

    $activateCentral = {
        try {
            $hostForm = $panel.FindForm()
            if ($hostForm -and -not $hostForm.IsDisposed) {
                if ($hostForm.WindowState -eq [System.Windows.Forms.FormWindowState]::Minimized) {
                    $hostForm.WindowState = [System.Windows.Forms.FormWindowState]::Normal
                }
                $hostForm.Show()
                $hostForm.Activate()
                $hostForm.BringToFront()
            }
        }
        catch { }
    }.GetNewClosure()

    $loadResults = {
        $logsFolder = Join-Path (Split-Path -Parent $workerScript) 'Logs'
        $report = Get-ChildItem -LiteralPath $logsFolder -Filter 'PW_CriarUsuariosLote_Relatorio_*.csv' -File -ErrorAction SilentlyContinue |
            Where-Object { $state.StartedAt -and $_.LastWriteTime -ge $state.StartedAt.AddSeconds(-2) } |
            Sort-Object LastWriteTime -Descending |
            Select-Object -First 1

        if (-not $report) {
            $resultSummary.Text = 'Nenhum relatório foi produzido nesta execução.'
            $resultGrid.DataSource = $null
            return $null
        }

        $state.ReportPath = $report.FullName
        $rows = @(Import-Csv -LiteralPath $report.FullName -Delimiter ';')
        $criados = @($rows | Where-Object { $_.Status -eq 'OK' -and $_.Acao -eq 'Criado' }).Count
        $falhasAcesso = @($rows | Where-Object { $_.Acessos -match ': erro -' }).Count
        $existentes = @($rows | Where-Object { $_.Status -eq 'OK' -and $_.Acao -eq 'JaExistia' }).Count
        $validos = @($rows | Where-Object { $_.Status -eq 'VALIDO' }).Count
        $invalidos = @($rows | Where-Object { $_.Status -eq 'INVALIDO' }).Count
        $errosResultado = @($rows | Where-Object { $_.Status -eq 'ERRO' }).Count

        $summary = [pscustomobject]@{
            Total       = $rows.Count
            Criados     = $criados
            FalhasAcesso = $falhasAcesso
            Existentes  = $existentes
            Validados   = $validos
            Invalidos   = $invalidos
            Erros       = $errosResultado
        }
        $resultSummary.Text = "Total: $($summary.Total)  |  Criados: $criados  |  Falhas de acesso: $falhasAcesso  |  Já existentes: $existentes  |  Inválidos: $invalidos  |  Erros: $errosResultado"
        $state.Rows=$rows
        & $refreshRows
        return $summary
    }.GetNewClosure()

    $exportResults = {
        param([Parameter(Mandatory)][string]$DestinationFolder)

        if (-not $state.ReportPath -or -not (Test-Path -LiteralPath $state.ReportPath -PathType Leaf)) {
            throw 'O relatório interno desta execução não foi localizado.'
        }

        Import-Module ImportExcel -ErrorAction Stop
        $rows = @(Import-Csv -LiteralPath $state.ReportPath -Delimiter ';')
        if ($rows.Count -eq 0) { throw 'O relatório não possui registros para exportação.' }

        if (-not (Test-Path -LiteralPath $DestinationFolder)) {
            New-Item -ItemType Directory -Path $DestinationFolder -Force | Out-Null
        }
        $exportFolder = Join-Path $DestinationFolder ("UsuariosPorDescricao_{0:yyyyMMdd_HHmmss}" -f (Get-Date))
        New-Item -ItemType Directory -Path $exportFolder -Force | Out-Null

        $files = New-Object System.Collections.Generic.List[string]
        foreach ($group in @($rows | Group-Object Description)) {
            $description = if ([string]::IsNullOrWhiteSpace($group.Name)) { 'Sem descrição' } else { $group.Name }
            $safeName = $description
            foreach ($invalidChar in [System.IO.Path]::GetInvalidFileNameChars()) {
                $safeName = $safeName.Replace($invalidChar, '_')
            }
            $safeName = ($safeName -replace '\s+', ' ').Trim()
            if ($safeName.Length -gt 80) { $safeName = $safeName.Substring(0, 80).Trim() }
            if ([string]::IsNullOrWhiteSpace($safeName)) { $safeName = 'SemDescricao' }

            $exportFile = Join-Path $exportFolder ("Usuarios_Descricao_{0}.xlsx" -f $safeName)
            @($group.Group | Sort-Object Email, UserName | Select-Object Email, Description, UserName, Status, Acao, Mensagem, Acessos) |
                Export-Excel -Path $exportFile -WorksheetName 'Usuarios' -AutoSize -ClearSheet
            $files.Add($exportFile)
        }

        $state.ExportPath = $exportFolder
        $openOutputButton.Visible = $openOutputButton.Enabled = $true
        & $writeCentralLog "EXPORTAÇÃO CONCLUÍDA | criar-usuarios | $exportFolder | $($files.Count) arquivo(s)"
        return [pscustomobject]@{ Folder = $exportFolder; Files = $files.ToArray() }
    }.GetNewClosure()
    $state.ExportAction = $exportResults

    $export.Add_Click({
        $folder=[Windows.Forms.FolderBrowserDialog]::new()
        $folder.Description='Selecione a pasta de destino para exportar o relatório completo'
        try {
            if ($folder.ShowDialog($panel.FindForm()) -eq 'OK') {
                $res=& $exportResults $folder.SelectedPath
                $statusLabel.Text="Exportação concluída em $($res.Folder)"
            }
        } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'Erro na exportação') }
        finally { $folder.Dispose() }
    }.GetNewClosure())

    & $appendLine 'Selecione uma planilha. A execução só começa após sua confirmação.' ([Drawing.Color]::LightSkyBlue)
    $fileButton.Add_Click({
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Filter = 'Planilhas Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Arquivos CSV (*.csv)|*.csv'
        $dialog.Title = 'Selecione a planilha de usuários'
        if ($dialog.ShowDialog($panel.FindForm()) -eq [System.Windows.Forms.DialogResult]::OK) {
            $fileBox.Text = $dialog.FileName
        }
    }.GetNewClosure())

    $openOutputButton.Add_Click({
        if ($state.ExportPath -and (Test-Path -LiteralPath $state.ExportPath -PathType Container)) {
            Start-Process explorer.exe -ArgumentList ('"{0}"' -f $state.ExportPath)
        }
    }.GetNewClosure())

    $legacyButton.Add_Click({
        if (-not (Test-Path -LiteralPath $legacyScript -PathType Leaf)) {
            [void][System.Windows.Forms.MessageBox]::Show("Script original não encontrado:`r`n$legacyScript", 'Erro', 'OK', 'Error')
            return
        }
        $answer = [System.Windows.Forms.MessageBox]::Show(
            'A versão original será aberta em uma janela separada. Deseja continuar?',
            'Executar versão original', 'YesNo', 'Question')
        if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
            Start-Process powershell.exe -WorkingDirectory (Split-Path -Parent $legacyScript) -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -MTA -File "{0}"' -f $legacyScript)
        }
    }.GetNewClosure())

    $backButton.Add_Click({ & $OnBack }.GetNewClosure())

    $runButton.Add_Click({
        if (-not (Test-Path -LiteralPath $workerScript -PathType Leaf)) {
            [void][System.Windows.Forms.MessageBox]::Show("Arquivo integrado não encontrado:`r`n$workerScript", 'Erro', 'OK', 'Error')
            return
        }
        if (-not (Test-Path -LiteralPath $fileBox.Text -PathType Leaf)) {
            [void][System.Windows.Forms.MessageBox]::Show('Selecione uma planilha válida.', 'Arquivo obrigatório', 'OK', 'Warning')
            return
        }
        if ([IO.Path]::GetExtension($fileBox.Text).ToLowerInvariant() -notin @('.csv', '.xlsx', '.xlsm')) {
            [void][System.Windows.Forms.MessageBox]::Show('O arquivo deve ser CSV, XLSX ou XLSM.', 'Formato inválido', 'OK', 'Warning')
            return
        }
        $question = @"
Arquivo: $($fileBox.Text)

A rotina criará usuários novos e manterá os dados cadastrais dos existentes.
Usuários novos e existentes receberão os acessos da planilha que ainda não possuem.
Linhas inválidas serão registradas no relatório e o lote continuará.

Deseja executar essas alterações no ProjectWise?
"@
        $answer = [Windows.Forms.MessageBox]::Show($panel.FindForm(),$question,'Confirmar criação em lote','YesNo','Warning','Button2')
        if ($answer -ne 'Yes') { return }

        $arguments = @(
            '-NoProfile', '-ExecutionPolicy', 'Bypass', '-MTA',
            '-File', (& $quoteArgument $workerScript),
            '-ModoIntegrado', '-NaoPausar',
            '-CaminhoArquivo', (& $quoteArgument $fileBox.Text)
        )
        # Sem switches opcionais: preserva cadastros e aplica os acessos informados.
        $startInfo = New-Object System.Diagnostics.ProcessStartInfo
        $startInfo.FileName = 'powershell.exe'
        $startInfo.Arguments = $arguments -join ' '
        $startInfo.WorkingDirectory = Split-Path -Parent $workerScript
        $startInfo.UseShellExecute = $false
        $startInfo.CreateNoWindow = $true

        $state.Cancelled = $false
        $state.Finished = $false
        $state.StartedAt = Get-Date
        $state.ReportPath = $null

        $state.LogPath = $null
        $state.LogLinesRead = 0
        $logBox.Clear()
        $resultGrid.DataSource = $null
        $resultSummary.Text = 'Execução em andamento. Aguarde o processamento.'
        $state.Rows=@()
        $state.OnlyPending=$false
        $state.Table=$false
        & $refreshTabs
        & $appendLine 'Iniciando a criação em lote e a validação de cada registro...' ([System.Drawing.Color]::LightSkyBlue)

        try {
            $process = New-Object System.Diagnostics.Process
            $process.StartInfo = $startInfo
            if (-not $process.Start()) { throw 'O processo não pôde ser iniciado.' }
            $state.Process = $process
            & $writeCentralLog "INÍCIO ROTINA INTEGRADA | criar-usuarios | PID $($process.Id) | $($fileBox.Text)"
            $statusLabel.Text = "Execução em andamento (PID $($process.Id))..."
            & $setRunning $true
            $timer.Start()
        }
        catch {
            & $setRunning $false
            & $appendLine ("Falha ao iniciar: " + $_.Exception.Message) ([System.Drawing.Color]::Salmon)
            $statusLabel.Text = 'Falha ao iniciar a execução.'
            & $writeCentralLog "ERRO AO INICIAR ROTINA INTEGRADA | criar-usuarios | $($_.Exception.Message)"
        }
    }.GetNewClosure())

    $cancelButton.Add_Click({
        if ($state.Process -and -not $state.Process.HasExited) {
            $answer = [System.Windows.Forms.MessageBox]::Show('Deseja interromper a execução atual?', 'Cancelar execução', 'YesNo', 'Warning')
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
                $state.Cancelled = $true
                $state.Process.Kill()
                & $appendLine 'Cancelamento solicitado pelo usuário.' ([System.Drawing.Color]::Khaki)
                & $writeCentralLog "CANCELAMENTO SOLICITADO | criar-usuarios | PID $($state.Process.Id)"
            }
        }
    }.GetNewClosure())

    $timer.Add_Tick({
        try {
            if ($state.Process -and -not $state.LogPath) {
                $logsFolder = Join-Path (Split-Path -Parent $workerScript) 'Logs'
                $currentLog = Get-ChildItem -LiteralPath $logsFolder -Filter 'PW_CriarUsuariosLote_*.log' -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.LastWriteTime -ge $state.StartedAt.AddSeconds(-2) } |
                    Sort-Object LastWriteTime -Descending |
                    Select-Object -First 1
                if ($currentLog) { $state.LogPath = $currentLog.FullName }
            }

            if ($state.LogPath -and (Test-Path -LiteralPath $state.LogPath)) {
                $logLines = @(Get-Content -LiteralPath $state.LogPath -Encoding UTF8 -ErrorAction SilentlyContinue)
                if ($logLines.Count -gt $state.LogLinesRead) {
                    for ($index = $state.LogLinesRead; $index -lt $logLines.Count; $index++) {
                        $line = [string]$logLines[$index]
                        $color = if ($line -match '\| ERROR \||Falha geral:') { [System.Drawing.Color]::Salmon } elseif ($line -match '\| WARN \|') { [System.Drawing.Color]::Khaki } elseif ($line -match '\| OK \|') { [System.Drawing.Color]::LightGreen } else { [System.Drawing.Color]::Gainsboro }
                        & $appendLine $line $color
                        if ($line -match 'Autenticação realizada') {
                            & $activateCentral
                            $statusLabel.Text = 'Autenticação concluída. Processando os usuários...'
                        }
                    }
                    $state.LogLinesRead = $logLines.Count
                }
            }

            if ($state.Process -and $state.Process.HasExited) {
                $timer.Stop()
                $exitCode = $state.Process.ExitCode
                & $setRunning $false
                & $activateCentral
                $summary = & $loadResults
                if ($state.Cancelled) {
                    $statusLabel.Text = 'Execução cancelada.'
                    & $writeCentralLog "ROTINA CANCELADA | criar-usuarios | Código $exitCode"
                }
                elseif ($exitCode -eq 0) {
                    if ($summary) {
                        $statusLabel.Text = "Concluído: $($summary.Criados) criado(s), $($summary.FalhasAcesso) com falha de acesso e $($summary.Existentes) já existente(s)."
                        $state.Table=$true; & $refreshTabs
                        $notification = "Execução concluída.`r`n`r`nTotal: $($summary.Total)`r`nCriados: $($summary.Criados)`r`nFalhas de acesso: $($summary.FalhasAcesso)`r`nJá existentes: $($summary.Existentes)`r`nInválidos: $($summary.Invalidos)`r`nErros: $($summary.Erros)`r`n`r`nDeseja exportar a lista de resultados?"
                        if ($state.ShowCompletionDialog) {
                            $exportAnswer = [System.Windows.Forms.MessageBox]::Show($panel.FindForm(), $notification, 'Resultado da criação de usuários', 'YesNo', 'Question')
                            if ($exportAnswer -eq [System.Windows.Forms.DialogResult]::Yes) {
                                $folderDialog = New-Object System.Windows.Forms.FolderBrowserDialog
                                $folderDialog.Description = 'Selecione a pasta onde a lista será exportada'
                                $folderDialog.ShowNewFolderButton = $true
                                if ($folderDialog.ShowDialog($panel.FindForm()) -eq [System.Windows.Forms.DialogResult]::OK) {
                                    try {
                                        $exportResult = & $exportResults $folderDialog.SelectedPath
                                        $statusLabel.Text = "Execução concluída. Lista exportada para: $($exportResult.Folder)"
                                        [void][System.Windows.Forms.MessageBox]::Show($panel.FindForm(), "Exportação concluída.`r`n`r`n$($exportResult.Files.Count) arquivo(s) criado(s) em:`r`n$($exportResult.Folder)", 'Exportação concluída', 'OK', 'Information')
                                    }
                                    catch {
                                        $statusLabel.Text = 'Execução concluída, mas ocorreu uma falha na exportação.'
                                        & $writeCentralLog "ERRO DE EXPORTAÇÃO | criar-usuarios | $($_.Exception.Message)"
                                        [void][System.Windows.Forms.MessageBox]::Show($panel.FindForm(), "Não foi possível exportar a lista:`r`n`r`n$($_.Exception.Message)", 'Falha na exportação', 'OK', 'Error')
                                    }
                                }
                                else {
                                    $statusLabel.Text = 'Execução concluída. Exportação cancelada pelo usuário.'
                                }
                            }
                        }
                    }
                    else {
                        $statusLabel.Text = 'Execução concluída, mas nenhum relatório foi localizado.'
                    }
                    & $appendLine 'Processo finalizado com sucesso.' ([System.Drawing.Color]::LightGreen)
                    & $writeCentralLog "FIM ROTINA INTEGRADA | criar-usuarios | Código 0 | Relatório: $($state.ReportPath)"
                }
                else {
                    $statusLabel.Text = "Execução concluída com erro (código $exitCode)."
                    & $appendLine "Processo finalizado com código de erro $exitCode." ([System.Drawing.Color]::Salmon)
                    $state.Table=$false; & $refreshTabs
                    [void][System.Windows.Forms.MessageBox]::Show($panel.FindForm(), "A rotina terminou com erro (código $exitCode). Consulte a guia Acompanhamento.", 'Falha na criação de usuários', 'OK', 'Error')
                    & $writeCentralLog "FIM ROTINA INTEGRADA COM ERRO | criar-usuarios | Código $exitCode"
                }
                $state.Finished = $true
                $state.Process.Dispose()
                $state.Process = $null
            }
        }
        catch {
            $timer.Stop()
            & $setRunning $false
            $statusLabel.Text = 'Falha ao atualizar a interface. A Central permanecerá aberta.'
            & $appendLine ("Erro da interface: " + $_.Exception.Message) ([System.Drawing.Color]::Salmon)
            & $writeCentralLog "ERRO DE INTERFACE | criar-usuarios | $($_.Exception.Message)"
            & $activateCentral
        }
    }.GetNewClosure())

    $panel.Add_Disposed({
        $timer.Stop()
        $timer.Dispose()
        if ($state.Process -and -not $state.Process.HasExited) {
            $state.Process.Kill()
        }
    }.GetNewClosure())

    $Parent.Controls.Add($panel)
    $panel.BringToFront()
    $panel.ResumeLayout($true)
    return $panel
}
