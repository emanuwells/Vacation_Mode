# Copia e confirma os descritores apenas para a área de preparação do migrador.
$ErrorActionPreference = 'Stop'
$items = [Console]::In.ReadToEnd() | ConvertFrom-Json
foreach ($item in $items) {
    $acl = Get-Acl -LiteralPath $item.source
    Set-Acl -LiteralPath $item.target -AclObject $acl
    $actual = Get-Acl -LiteralPath $item.target
    if ($acl.Sddl -ne $actual.Sddl) {
        throw "ACL divergente no destino preparado: $($item.target)"
    }
}
