$script:prefFile = Join-Path $env:LOCALAPPDATA 'CentralProjectWise\conexao.json'
$env:PW_CENTRAL_LOGIN = Join-Path $PSScriptRoot 'LoginCentral.ps1'
$env:PW_CENTRAL_DS = '01SSRV305.ECSC.ECORODOVIAS.CORP:ecorodovias-pw-01'
$env:PW_CENTRAL_MODE = 'IMS'
if (Test-Path -LiteralPath $script:prefFile) {
    try {
        $pref = Get-Content -LiteralPath $script:prefFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($pref.Mode -notin 'Manual','IMS' -or $pref.Datasource -notmatch '^[^:\s]+:.+$') { throw 'Configuração inválida' }
        $env:PW_CENTRAL_DS = $pref.Datasource
        $env:PW_CENTRAL_MODE = $pref.Mode
    } catch {
        $env:PW_CENTRAL_MODE = 'Manual'
        [void][Windows.Forms.MessageBox]::Show('Não foi possível ler a configuração. Confira a fonte de dados antes de executar uma rotina.', 'ProjectWise')
    }
}

function Stop-CentralProbe {
    $script:probeTimer.Stop()
    if ($script:probeJob) {
        Remove-Job -Job $script:probeJob -Force -ErrorAction SilentlyContinue
        $script:probeJob = $null
    }
}

function Start-CentralProbe {
    Stop-CentralProbe
    $script:pwStatus.ForeColor = $script:Palette.Muted
    if ($env:PW_CENTRAL_MODE -eq 'Manual') {
        $script:pwStatus.Text = 'ProjectWise • Login manual'
        return
    }
    $script:pwStatus.Text = 'Verificando Bentley IMS…'
    try {
        $script:probeJob = Start-Job -ScriptBlock {
            $ErrorActionPreference = 'Stop'
            Import-Module PWPS_DAB -DisableNameChecking | Out-Null
            & $env:PW_CENTRAL_LOGIN -Probe
        }
        $script:probeTimer.Start()
    } catch { $script:pwStatus.Text = 'IMS • Teste indisponível' }
}

function Connect-HomePreferences {
    param($web,$save)
    $web.Add_Click({
        try {
            $python = Get-CentralPythonExecutable
            if (!$python) { throw 'Python indisponivel.' }
            $arquivo = Join-Path $script:ExecutorRoot '..\ExecucaoManualUsuario\PWDM_Gerenciamento_Participantes_V2\configurar_web.py'
            $info = [Diagnostics.ProcessStartInfo]::new($python, ('"{0}"' -f $arquivo))
            $info.UseShellExecute = $false
            $info.CreateNoWindow = $true
            $info.EnvironmentVariables.Remove('DEBUG')
            $info.EnvironmentVariables.Remove('PWDEBUG')
            $proc = [Diagnostics.Process]::Start($info)
            try {
                $form.Enabled = $false
                while (!$proc.WaitForExit(100)) { [Windows.Forms.Application]::DoEvents() }
                if ($proc.ExitCode) { throw 'Verifique a instalacao do Python, Tk e Playwright.' }
            } finally { $form.Enabled = $true; $proc.Dispose(); $form.Activate() }
        } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message) }
    })
    $save.Add_Click({
        try {
            $target = $script:HomeDS.Text.Trim()
            if ($target -notmatch '^[^:\s]+:.+$') { throw 'Informe servidor:base.' }
            $method = @('IMS','Manual')[$script:HomeMode.SelectedIndex]
            [void][IO.Directory]::CreateDirectory((Split-Path $script:prefFile))
            @{Datasource=$target; Mode=$method} | ConvertTo-Json | Set-Content -LiteralPath $script:prefFile -Encoding UTF8
            $env:PW_CENTRAL_DS = $target
            $env:PW_CENTRAL_MODE = $method
            Start-CentralProbe
            $script:SaveStatus.Text = 'Configurações salvas.'
        } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message) }
    })
}

$script:pwStatus = New-Object Windows.Forms.ToolStripStatusLabel
$script:pwStatus.Add_TextChanged({
    $script:ProbeInfo.Text=$this.Text
    $script:header.Invalidate()
})
$script:probeJob = $null
$script:probeTimer = New-Object Windows.Forms.Timer
$script:probeTimer.Interval = 500
$script:probeTimer.Add_Tick({
    $job = $script:probeJob
    if (!$job) { return }
    if ($job.State -eq 'Running' -and ((Get-Date) - $job.PSBeginTime).TotalSeconds -lt 90) { return }
    $name = Receive-Job $job -ErrorAction SilentlyContinue | Select-Object -Last 1
    if ($job.State -eq 'Completed' -and $name) {
        $script:pwStatus.Text = "IMS verificado às $(Get-Date -Format HH:mm) • $name"
        $script:pwStatus.ForeColor = $script:Palette.Accent
    } else {
        $script:pwStatus.Text = 'IMS não confirmado • Verifique a conexão'
        $script:pwStatus.ForeColor = $script:Palette.Alert
    }
    Stop-CentralProbe
})
