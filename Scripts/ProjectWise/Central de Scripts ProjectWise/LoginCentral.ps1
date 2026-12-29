param([string]$FixedDatasource, [switch]$NoWorkDir, [switch]$Probe)
$ErrorActionPreference = 'Stop'
$target = if ($FixedDatasource) { $FixedDatasource } else { $env:PW_CENTRAL_DS }
if (!$target) { throw 'Datasource da Central ausente.' }
$options = @{ DatasourceName = $target; ErrorAction = 'Stop' }
if ($NoWorkDir -or $Probe) { $options.DoNotCreateWorkingDirectory = $true }
$ok = $false
if ($env:PW_CENTRAL_MODE -eq 'IMS') {
    try { $ok = New-PWLogin @options -BentleyIMS }
    catch { if ($Probe) { throw } }
}
if (!$ok -and !$Probe) {
    $ok = New-PWLogin @options -UseGui
}
if (!$ok) { throw "Login cancelado ou indisponivel em $target." }
try {
    if ((Get-PWCurrentDatasource) -ne $target) { throw "Fonte diferente de $target. Operacao interrompida." }
    $user = Get-PWCurrentUser
    if (!$user.Name) { throw 'Usuario ProjectWise nao identificado.' }
}
catch {
    Undo-PWLogin -ErrorAction SilentlyContinue | Out-Null
    throw
}
if ($Probe) {
    Undo-PWLogin | Out-Null
    return $user.Name
}
return $true
