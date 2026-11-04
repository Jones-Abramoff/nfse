param([string]$AssemblyPath = 'build-sp/bin/nfseabrasf.exe')
$ErrorActionPreference = 'Stop'
[void][Reflection.Assembly]::LoadFrom((Resolve-Path $AssemblyPath))
function Assert($condition, $message) {
    if (-not $condition) { throw $message }
}
$sp = [nfseabrasf.NfseMunicipio]::CriarServico('3550308', '010701')
Assert ($sp.cTribNac -eq '010701') 'SP: código nacional alterado'
Assert ($null -eq $sp.cTribMun) 'SP: recebeu desdobramento municipal do Rio'
Assert ($sp.cNBS -eq '115013000') 'SP: NBS de suporte em TI ausente'
foreach ($municipal in @('2919', '02919', ' 2919 ')) {
    $mapped = [nfseabrasf.NfseMunicipio]::CriarServico('3550308', $municipal)
    Assert ($mapped.cTribNac -eq '010701') "SP: conversao incorreta de $municipal"
    Assert ($mapped.cNBS -eq '115013000') "SP: NBS ausente para codigo municipal $municipal"
    Assert ($null -eq $mapped.cTribMun) 'SP: codigo municipal legado enviado como desdobramento nacional'
}
$serializer = New-Object System.Xml.Serialization.XmlSerializer($sp.GetType())
$writer = New-Object System.IO.StringWriter
$serializer.Serialize($writer, $sp)
$xml = [xml]$writer.ToString()
Assert ($xml.SelectSingleNode("//*[local-name()='cTribNac']").InnerText -eq '010701') 'Codigo nacional ausente do XML'
Assert ($null -eq $xml.SelectSingleNode("//*[local-name()='cTribMun']")) 'cTribMun deve ser omitido quando nao configurado'
Assert ($xml.SelectSingleNode("//*[local-name()='cNBS']").InnerText -eq '115013000') 'NBS incorreto no XML'
$other = [nfseabrasf.NfseMunicipio]::CriarServico('3550308', '010101')
Assert ($null -eq $other.cNBS) 'NBS de suporte nao deve ser aplicado a outros servicos'
foreach ($case in @(@('010701','010701','003'), @('070298','070202','098'), @('140613','140601','013'), @('310105','310104','001'), @('010101','010101','001'))) {
    $rj = [nfseabrasf.NfseMunicipio]::CriarServico('3304557', $case[0])
    Assert ($rj.cTribNac -eq $case[1] -and $rj.cTribMun -eq $case[2]) "Mapeamento RJ alterado: $($case[0])"
    Assert ($null -eq $rj.cNBS) 'NBS do Rio alterado indevidamente'
}
foreach ($invalid in @('', '10701', '12345', '0107.01', 'ABCDEF')) {
    $rejected = $false
    try { [void][nfseabrasf.NfseMunicipio]::CriarServico('3550308', $invalid) } catch { $rejected = $true }
    Assert $rejected "SP aceitou código inválido: $invalid"
}
Write-Output 'OK: XML SP, regressao RJ e codigos invalidos.'
