<#
.SYNOPSIS
    Relatório de dispositivos do Intune: conformidade, sincronização e criptografia.

.DESCRIPTION
    Lê os dispositivos gerenciados pelo Intune via Microsoft Graph e gera um CSV completo
    e um relatório HTML com:
      - resumo (total, conformes, não conformes, sem sincronizar, sem criptografia)
      - dispositivos fora de conformidade
      - dispositivos sem sincronizar há mais de N dias
      - computadores (Windows/macOS) sem criptografia
      - quantidade por sistema operacional
    Somente leitura: nada é alterado no tenant.

.PARAMETER StaleDays
    Dias sem sincronizar para considerar o dispositivo parado. Padrão: 30.

.PARAMETER OutputFolder
    Pasta onde salvar o CSV e o HTML. Padrão: .\relatorios

.PARAMETER Demo
    Usa dados fictícios, sem conectar a nenhum tenant. Serve para demonstrar o relatório.

.EXAMPLE
    .\Get-IntuneDeviceReport.ps1 -Demo

.EXAMPLE
    .\Get-IntuneDeviceReport.ps1 -StaleDays 15 -OutputFolder D:\Relatorios

.NOTES
    Requer o módulo Microsoft.Graph:  Install-Module Microsoft.Graph -Scope CurrentUser
    Permissão Graph (delegada ou de aplicativo): DeviceManagementManagedDevices.Read.All
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 365)]
    [int]$StaleDays = 30,

    [string]$OutputFolder = (Join-Path -Path (Get-Location) -ChildPath 'relatorios'),

    [switch]$Demo
)

$ErrorActionPreference = 'Stop'

#region Funções auxiliares
function New-HtmlReport {
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][System.Collections.IDictionary]$Summary,
        [Parameter(Mandatory)][object[]]$Sections,
        [Parameter(Mandatory)][string]$Path
    )
    $enc = { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }
    $css = @'
body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1f2937;background:#f9fafb}
h1{margin:0 0 4px;font-size:22px}
h2{margin:28px 0 8px;font-size:16px;color:#111827}
.meta{color:#6b7280;margin:0 0 16px;font-size:13px}
.cards{display:flex;flex-wrap:wrap;gap:12px}
.card{background:#fff;border:1px solid #e5e7eb;border-radius:8px;padding:12px 16px;min-width:150px}
.card .v{font-size:24px;font-weight:600}
.card .k{font-size:12px;color:#6b7280}
table{border-collapse:collapse;width:100%;background:#fff;font-size:13px}
th,td{border:1px solid #e5e7eb;padding:6px 8px;text-align:left}
th{background:#f3f4f6}
tr:nth-child(even) td{background:#fafafa}
.ok{color:#047857}
.note{color:#6b7280;font-size:13px}
'@
    $cards = foreach ($key in $Summary.Keys) {
        "<div class='card'><div class='v'>$(& $enc $Summary[$key])</div><div class='k'>$(& $enc $key)</div></div>"
    }
    $parts = foreach ($s in $Sections) {
        $items = @($s.Rows | Where-Object { $_ })
        $note = if ($s.Note) { "<p class='note'>$(& $enc $s.Note)</p>" } else { '' }
        if ($items.Count -eq 0) {
            "<h2>$(& $enc $s.Title)</h2>$note<p class='ok'>Nenhum item encontrado.</p>"
        }
        else {
            "<h2>$(& $enc $s.Title) ($($items.Count))</h2>$note" + (($items | ConvertTo-Html -Fragment) -join "`n")
        }
    }
    $doc = @"
<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><title>$(& $enc $Title)</title><style>$css</style></head>
<body>
<h1>$(& $enc $Title)</h1>
<p class="meta">Gerado em $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p>
<div class="cards">$($cards -join '')</div>
$($parts -join "`n")
</body></html>
"@
    [System.IO.File]::WriteAllText($Path, $doc, (New-Object System.Text.UTF8Encoding $false))
}

function New-DemoDevice {
    param([int]$Count = 60)
    $rnd = New-Object System.Random 42
    $catalog = @(
        @{ OS = 'Windows'; Version = '10.0.22631.4460'; Model = 'Latitude 5440'; Maker = 'Dell Inc.' }
        @{ OS = 'Windows'; Version = '10.0.19045.5131'; Model = 'ThinkPad E14';  Maker = 'LENOVO' }
        @{ OS = 'Windows'; Version = '10.0.26100.2314'; Model = 'EliteBook 840'; Maker = 'HP' }
        @{ OS = 'iOS';     Version = '18.1';            Model = 'iPhone 14';     Maker = 'Apple' }
        @{ OS = 'Android'; Version = '14';              Model = 'Galaxy A54';    Maker = 'samsung' }
        @{ OS = 'macOS';   Version = '15.1';            Model = 'MacBook Air';   Maker = 'Apple' }
    )
    $names  = 'ana.souza', 'bruno.lima', 'carla.mendes', 'diego.alves', 'elisa.rocha',
              'fabio.nunes', 'gabi.torres', 'heitor.melo', 'iris.campos', 'joao.pires'
    $states = @('compliant') * 12 + 'noncompliant', 'noncompliant', 'inGracePeriod', 'unknown'

    for ($i = 1; $i -le $Count; $i++) {
        $c    = $catalog[$rnd.Next($catalog.Count)]
        $user = $names[$rnd.Next($names.Count)]
        $isPc = $c.OS -in 'Windows', 'macOS'
        [pscustomobject]@{
            DeviceName             = if ($isPc) { 'NB-{0:D3}' -f $i } else { '{0}_{1}' -f $user.Split('.')[0], $c.Model.Replace(' ', '') }
            UserPrincipalName      = "$user@contoso.com.br"
            OperatingSystem        = $c.OS
            OsVersion              = $c.Version
            ComplianceState        = $states[$rnd.Next($states.Count)]
            LastSyncDateTime       = (Get-Date).AddDays(-$(if ($rnd.Next(100) -lt 85) { $rnd.Next(0, 8) } else { $rnd.Next(31, 120) })).AddMinutes(-$rnd.Next(0, 1440))
            IsEncrypted            = if ($isPc) { $rnd.Next(10) -gt 1 } else { $true }
            ManagedDeviceOwnerType = if ($isPc) { 'company' } else { 'personal' }
            Model                  = $c.Model
            Manufacturer           = $c.Maker
            SerialNumber           = 'SN{0:D8}' -f $rnd.Next(1, 99999999)
        }
    }
}

function Get-GraphDevice {
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.DeviceManagement)) {
        throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.DeviceManagement
    if (-not (Get-MgContext)) {
        Connect-MgGraph -Scopes 'DeviceManagementManagedDevices.Read.All' -NoWelcome
    }
    $props = 'deviceName', 'userPrincipalName', 'operatingSystem', 'osVersion', 'complianceState',
             'lastSyncDateTime', 'isEncrypted', 'managedDeviceOwnerType', 'model', 'manufacturer', 'serialNumber'
    Get-MgDeviceManagementManagedDevice -All -Property $props | ForEach-Object {
        [pscustomobject]@{
            DeviceName             = $_.DeviceName
            UserPrincipalName      = $_.UserPrincipalName
            OperatingSystem        = $_.OperatingSystem
            OsVersion              = $_.OsVersion
            ComplianceState        = [string]$_.ComplianceState
            LastSyncDateTime       = $_.LastSyncDateTime
            IsEncrypted            = [bool]$_.IsEncrypted
            ManagedDeviceOwnerType = [string]$_.ManagedDeviceOwnerType
            Model                  = $_.Model
            Manufacturer           = $_.Manufacturer
            SerialNumber           = $_.SerialNumber
        }
    }
}
#endregion

$devices = if ($Demo) { New-DemoDevice } else { Get-GraphDevice }
$now = Get-Date

$rows = foreach ($d in $devices) {
    $days = if ($d.LastSyncDateTime) { [int]($now - [datetime]$d.LastSyncDateTime).TotalDays } else { $null }
    [pscustomobject]@{
        Dispositivo   = $d.DeviceName
        Usuario       = $d.UserPrincipalName
        Sistema       = $d.OperatingSystem
        Versao        = $d.OsVersion
        Conformidade  = [string]$d.ComplianceState
        UltimaSync    = if ($d.LastSyncDateTime) { ([datetime]$d.LastSyncDateTime).ToString('dd/MM/yyyy HH:mm') } else { '' }
        DiasSemSync   = $days
        Criptografado = if ($d.IsEncrypted) { 'Sim' } else { 'Não' }
        Propriedade   = if ([string]$d.ManagedDeviceOwnerType -eq 'company') { 'Empresa' } else { 'Pessoal' }
        Modelo        = ("{0} {1}" -f $d.Manufacturer, $d.Model).Trim()
        Serie         = $d.SerialNumber
    }
}
$rows = @($rows)

$nonCompliant = @($rows | Where-Object { $_.Conformidade -ne 'compliant' } | Sort-Object Conformidade, Dispositivo)
$stale        = @($rows | Where-Object { $null -eq $_.DiasSemSync -or $_.DiasSemSync -gt $StaleDays } | Sort-Object DiasSemSync -Descending)
$noCrypto     = @($rows | Where-Object { $_.Sistema -in 'Windows', 'macOS' -and $_.Criptografado -eq 'Não' } | Sort-Object Dispositivo)
$byOs         = @($rows | Group-Object Sistema | Sort-Object Count -Descending |
                  Select-Object @{ n = 'Sistema'; e = { $_.Name } }, @{ n = 'Quantidade'; e = { $_.Count } })

$summary = [ordered]@{
    'Dispositivos'                 = $rows.Count
    'Conformes'                    = @($rows | Where-Object { $_.Conformidade -eq 'compliant' }).Count
    'Fora de conformidade'         = $nonCompliant.Count
    "Sem sync há +$StaleDays dias" = $stale.Count
    'PCs sem criptografia'         = $noCrypto.Count
}

$OutputFolder = (New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false).FullName
$stamp    = Get-Date -Format 'yyyyMMdd-HHmm'
$csvPath  = Join-Path $OutputFolder "intune-dispositivos-$stamp.csv"
$htmlPath = Join-Path $OutputFolder "intune-dispositivos-$stamp.html"

$rows | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false

$title = 'Relatório de dispositivos Intune'
if ($Demo) { $title = "[DEMO, dados fictícios] $title" }

New-HtmlReport -Title $title -Summary $summary -Path $htmlPath -Sections @(
    @{ Title = 'Fora de conformidade'; Rows = $nonCompliant }
    @{ Title = "Sem sincronizar há mais de $StaleDays dias"; Rows = $stale; Note = 'Candidatos a verificação com o usuário, retire ou limpeza.' }
    @{ Title = 'Computadores sem criptografia'; Rows = $noCrypto; Note = 'Ative o BitLocker (Windows) ou FileVault (macOS) por política.' }
    @{ Title = 'Dispositivos por sistema operacional'; Rows = $byOs }
)

Write-Host ''
foreach ($k in $summary.Keys) { Write-Host ('{0,-28} {1}' -f $k, $summary[$k]) }
Write-Host ''
Write-Host "CSV : $csvPath"
Write-Host "HTML: $htmlPath"

[pscustomobject]@{ Csv = $csvPath; Html = $htmlPath }
