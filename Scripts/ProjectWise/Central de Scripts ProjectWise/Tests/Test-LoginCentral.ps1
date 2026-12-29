# Sem rede. As funcoes locais substituem os cmdlets do ProjectWise.
$ErrorActionPreference = 'Stop'
$originalMode = $env:PW_CENTRAL_MODE
$originalDS = $env:PW_CENTRAL_DS
$login = Join-Path $PSScriptRoot '..\LoginCentral.ps1'
function New-PWLogin {
    param([switch]$BentleyIMS,[switch]$UseGui,$DatasourceName)
    if ($DatasourceName -ne $expected) { throw 'Destino incorreto' }
    if ($BentleyIMS) {
        $trace.calls += 'I'
        if ($imsError) { throw 'IMS indisponivel' }
        return $ims
    }
    if ($UseGui) { $trace.calls += 'M'; return $manual }
    throw 'Metodo incorreto'
}
function Get-PWCurrentDatasource { $current }
function Get-PWCurrentUser { @{ Name = 'Teste' } }
function Undo-PWLogin { $trace.calls += 'U' }
function Assert-Login($order, $result, $options = @{}) {
    $trace = @{calls=""}
    try { $actual = & $login @options } catch { $actual = 'erro' }
    if ($order -ne $trace.calls -or "$result" -ne "$actual") { throw "Esperado $order/$result, recebido $trace.calls/$actual" }
}
try {
    $env:PW_CENTRAL_DS = $current = $expected = 'servidor:base'
    $env:PW_CENTRAL_MODE = 'IMS'
    $imsError = $false
    $ims = $manual = $true
    Assert-Login I True
    Assert-Login IU Teste @{Probe=$true}
    $ims = $false
    Assert-Login IM True
    Assert-Login I erro @{Probe=$true}
    $imsError = $true
    Assert-Login IM True
    $manual = $false
    Assert-Login IM erro
    $env:PW_CENTRAL_MODE = 'Manual'
    $manual = $true
    Assert-Login M True
    $current = 'outra:base'
    Assert-Login MU erro
    $expected = $current
    Assert-Login M True @{FixedDatasource=$current}
    'OK - 9 cenarios'
} finally {
    $env:PW_CENTRAL_MODE = $originalMode
    $env:PW_CENTRAL_DS = $originalDS
}

