param([string]$AssemblyPath = 'bin/Release/nfseabrasf.exe')
$ErrorActionPreference = 'Stop'
[void][Reflection.Assembly]::LoadFrom((Resolve-Path $AssemblyPath))
function Assert($condition, $message) {
    if (-not $condition) { throw $message }
}
foreach ($mun in @('', ' ', '003', '098')) {
    $service = [nfseabrasf.NfseMunicipio]::CriarServico('010701', $mun, '1.1501.30.00', 'TESTE')
    $serializer = New-Object System.Xml.Serialization.XmlSerializer($service.GetType())
    $writer = New-Object System.IO.StringWriter
    $serializer.Serialize($writer, $service)
    $xml = [xml]$writer.ToString()
    Assert ($xml.SelectSingleNode("//*[local-name()='cTribNac']").InnerText -eq '010701') 'cTribNac'
    Assert ($xml.SelectSingleNode("//*[local-name()='cNBS']").InnerText -eq '115013000') 'NBS'
    $node = $xml.SelectSingleNode("//*[local-name()='cTribMun']")
    if ($mun.Trim()) { Assert ($node.InnerText -eq $mun) 'cTribMun' }
    else { Assert ($null -eq $node) 'Tag municipal deveria ser omitida' }
}
$empty = [nfseabrasf.NfseMunicipio]::CriarServico('010701', $null, $null, 'TESTE')
Assert ($null -eq $empty.cNBS -and $null -eq $empty.cTribMun) 'Valores presumidos'
foreach ($case in @(@('','',''), @('02919','',''), @('010701','01',''), @('010701','00A',''), @('010701','','1234'))) {
    $reject = $false
    try { [void][nfseabrasf.NfseMunicipio]::CriarServico($case[0],$case[1],$case[2],'TESTE') }
    catch { $reject = $_.Exception.GetBaseException().Message.Contains('TESTE') }
    Assert $reject "Aceitou valor invalido $case"
}
Write-Output 'OK: XML e validacao de codigos de servico.'
