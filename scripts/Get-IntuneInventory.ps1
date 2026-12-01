<#
.SYNOPSIS
    Inventário de hardware e software dos dispositivos gerenciados pelo Intune.

.DESCRIPTION
    Hardware: fabricante, modelo, série, versão do Windows (com nome da release), disco total e livre,
    data de matrícula e última sincronização de cada dispositivo.
    Software: aplicativos detectados pelo Intune, com versão, fabricante e quantidade de dispositivos.
    Alertas:
      - computadores ainda em Windows 10 (fim do suporte padrão em 14/10/2025)
      - disco com menos de 10% livre
      - aplicativos da lista de observação (padrão: ferramentas de acesso remoto e torrent),
        com os dispositivos onde aparecem
    Somente leitura: nada é alterado no tenant.

.PARAMETER WatchList
    Expressão regular com nomes de aplicativos a vigiar. Padrão: acesso remoto não gerenciado e torrent.

.PARAMETER LowDiskPercent
    Percentual de disco livre abaixo do qual o dispositivo entra no alerta. Padrão: 10.

.PARAMETER OutputFolder
    Pasta dos CSVs e do HTML. Padrão: .\relatorios

.PARAMETER Demo
    Usa dados fictícios, sem conectar a nenhum tenant.

.EXAMPLE
    .\Get-IntuneInventory.ps1 -Demo

.EXAMPLE
    .\Get-IntuneInventory.ps1 -WatchList 'TeamViewer|AnyDesk|WinRAR|Spotify'

.NOTES
    Requer o módulo Microsoft.Graph:  Install-Module Microsoft.Graph -Scope CurrentUser
    Permissão Graph: DeviceManagementManagedDevices.Read.All
    O inventário de software vem de "Aplicativos descobertos" do Intune, atualizado pelo
    agente do Intune em ciclos de até 7 dias em Windows.
#>
[CmdletBinding()]
param(
    [string]$WatchList = 'TeamViewer|AnyDesk|RustDesk|Ammyy|UltraViewer|uTorrent|BitTorrent|qBittorrent',

    [ValidateRange(1, 50)]
    [int]$LowDiskPercent = 10,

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

function Get-WindowsRelease([string]$Version) {
    if ($Version -notmatch '^10\.0\.(\d+)') { return '' }
    $build = [int]$Matches[1]
    $map = @{
        26200 = 'Windows 11 25H2'; 26100 = 'Windows 11 24H2'; 22631 = 'Windows 11 23H2'
        22621 = 'Windows 11 22H2'; 22000 = 'Windows 11 21H2'
        19045 = 'Windows 10 22H2'; 19044 = 'Windows 10 21H2'; 19043 = 'Windows 10 21H1'; 19042 = 'Windows 10 20H2'
    }
    if ($map.ContainsKey($build)) { return $map[$build] }
    if ($build -ge 22000) { "Windows 11 (build $build)" } else { "Windows 10 (build $build)" }
}

function New-DemoData {
    $rnd = New-Object System.Random 11
    $models = @(
        @{ Maker = 'Dell Inc.'; Model = 'Latitude 5440'; Disk = 256 }
        @{ Maker = 'Dell Inc.'; Model = 'Latitude 3420'; Disk = 256 }
        @{ Maker = 'LENOVO';    Model = 'ThinkPad E14 Gen 5'; Disk = 512 }
        @{ Maker = 'HP';        Model = 'ProBook 440 G9'; Disk = 256 }
        @{ Maker = 'HP';        Model = 'EliteDesk 800 G6'; Disk = 512 }
    )
    $builds = '10.0.26100.2605', '10.0.26100.2605', '10.0.22631.4602', '10.0.26200.6584', '10.0.19045.5247'
    $names  = 'ana.souza', 'bruno.lima', 'carla.mendes', 'diego.alves', 'elisa.rocha', 'fabio.nunes',
              'gabi.torres', 'heitor.melo', 'iris.campos', 'joao.pires', 'karina.dias', 'lucas.prado'
    $devices = for ($i = 1; $i -le 48; $i++) {
        $m = $models[$rnd.Next($models.Count)]
        $total = [int64]$m.Disk * 1GB
        $freePct = if ($rnd.Next(100) -lt 12) { $rnd.Next(2, 9) } else { $rnd.Next(15, 70) }
        [pscustomobject]@{
            Id                       = "demo-$i"
            DeviceName               = 'NB-{0:D3}' -f $i
            UserPrincipalName        = "$($names[$rnd.Next($names.Count)])@contoso.com.br"
            Manufacturer             = $m.Maker
            Model                    = $m.Model
            SerialNumber             = '{0}{1:D7}' -f ('ABCDEFGH'[$rnd.Next(8)]), $rnd.Next(1, 9999999)
            OperatingSystem          = 'Windows'
            OsVersion                = $builds[$rnd.Next($builds.Count)]
            TotalStorageSpaceInBytes = $total
            FreeStorageSpaceInBytes  = [int64]($total * $freePct / 100)
            EnrolledDateTime         = (Get-Date).AddDays(-$rnd.Next(30, 1400))
            LastSyncDateTime         = (Get-Date).AddHours(-$rnd.Next(1, 200))
            ManagedDeviceOwnerType   = 'company'
        }
    }
    $catalog = @(
        @('Microsoft 365 Apps for business - pt-br', 'Microsoft Corporation', 46),
        @('Google Chrome', 'Google LLC', 41), @('Microsoft Edge', 'Microsoft Corporation', 48),
        @('Adobe Acrobat Reader', 'Adobe', 37), @('7-Zip 24.08 (x64)', 'Igor Pavlov', 22),
        @('Zoom Workplace', 'Zoom Video Communications, Inc.', 15), @('Microsoft Teams', 'Microsoft Corporation', 47),
        @('WinRAR 6.24 (64-bit)', 'win.rar GmbH', 9), @('Java 8 Update 381', 'Oracle Corporation', 7),
        @('AnyDesk', 'AnyDesk Software GmbH', 4), @('TeamViewer', 'TeamViewer', 3), @('uTorrent', 'BitTorrent Inc.', 1),
        @('Notepad++ (64-bit x64)', 'Notepad++ Team', 12), @('VLC media player', 'VideoLAN', 10)
    )
    $apps = foreach ($c in $catalog) {
        $versions = 1 + $rnd.Next(0, 3)
        $left = [int]$c[2]
        for ($v = 1; $v -le $versions -and $left -gt 0; $v++) {
            $count = if ($v -eq $versions) { $left } else { [math]::Max(1, [int]($left * 0.6)) }
            $left -= $count
            [pscustomobject]@{
                Id = "app-$($c[0])-$v"; DisplayName = $c[0]; Publisher = $c[1]; Platform = 'windows'
                Version = '{0}.{1}.{2}' -f (1 + $rnd.Next(30)), $rnd.Next(10), $rnd.Next(1000); DeviceCount = $count
            }
        }
    }
    $appDevices = @{}
    foreach ($a in $apps) {
        $appDevices[$a.Id] = @(1..$a.DeviceCount | ForEach-Object { $devices[$rnd.Next($devices.Count)] } | Select-Object -Unique)
    }
    @{ Devices = @($devices); Apps = @($apps); AppDevices = $appDevices }
}

function Get-GraphData {
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.DeviceManagement)) {
        throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.DeviceManagement
    if (-not (Get-MgContext)) { Connect-MgGraph -Scopes 'DeviceManagementManagedDevices.Read.All' -NoWelcome }

    $props = 'id', 'deviceName', 'userPrincipalName', 'manufacturer', 'model', 'serialNumber', 'operatingSystem',
             'osVersion', 'totalStorageSpaceInBytes', 'freeStorageSpaceInBytes', 'enrolledDateTime',
             'lastSyncDateTime', 'managedDeviceOwnerType'
    $devices = @(Get-MgDeviceManagementManagedDevice -All -Property $props)
    $apps = @(Get-MgDeviceManagementDetectedApp -All | ForEach-Object {
        [pscustomobject]@{
            Id = $_.Id; DisplayName = $_.DisplayName; Publisher = $_.Publisher; Platform = [string]$_.Platform
            Version = $_.Version; DeviceCount = [int]$_.DeviceCount
        }
    })
    $appDevices = @{}
    if ($WatchList) {
        foreach ($a in ($apps | Where-Object { $_.DisplayName -match $WatchList })) {
            $appDevices[$a.Id] = @(Get-MgDeviceManagementDetectedAppManagedDevice -DetectedAppId $a.Id -All)
        }
    }
    @{ Devices = $devices; Apps = $apps; AppDevices = $appDevices }
}
#endregion

$data = if ($Demo) { New-DemoData } else { Get-GraphData }

# ---------- Hardware ----------
$hardware = foreach ($d in $data.Devices) {
    $total = [double]$d.TotalStorageSpaceInBytes
    $free  = [double]$d.FreeStorageSpaceInBytes
    $isWin = [string]$d.OperatingSystem -eq 'Windows'
    [pscustomobject]@{
        Dispositivo = $d.DeviceName
        Usuario     = $d.UserPrincipalName
        Fabricante  = $d.Manufacturer
        Modelo      = $d.Model
        Serie       = $d.SerialNumber
        Sistema     = $d.OperatingSystem
        Versao      = $d.OsVersion
        Release     = if ($isWin) { Get-WindowsRelease $d.OsVersion } else { '' }
        DiscoGB     = if ($total -gt 0) { [math]::Round($total / 1GB) } else { $null }
        LivreGB     = if ($total -gt 0) { [math]::Round($free / 1GB, 1) } else { $null }
        LivrePct    = if ($total -gt 0) { [math]::Round(100 * $free / $total) } else { $null }
        Matriculado = if ($d.EnrolledDateTime) { ([datetime]$d.EnrolledDateTime).ToString('dd/MM/yyyy') } else { '' }
        UltimaSync  = if ($d.LastSyncDateTime) { ([datetime]$d.LastSyncDateTime).ToString('dd/MM/yyyy HH:mm') } else { '' }
        Propriedade = if ([string]$d.ManagedDeviceOwnerType -eq 'company') { 'Empresa' } else { 'Pessoal' }
    }
}
$hardware = @($hardware | Sort-Object Dispositivo)

$win10   = @($hardware | Where-Object { $_.Release -like 'Windows 10*' })
$lowDisk = @($hardware | Where-Object { $null -ne $_.LivrePct -and $_.LivrePct -lt $LowDiskPercent } | Sort-Object LivrePct)
$byModel = @($hardware | Group-Object Fabricante, Modelo | Sort-Object Count -Descending |
             Select-Object @{ n = 'Modelo'; e = { $_.Name -replace ', ', ' ' } }, @{ n = 'Quantidade'; e = { $_.Count } })
$byRelease = @($hardware | Where-Object Release | Group-Object Release | Sort-Object Name -Descending |
               Select-Object @{ n = 'Versao'; e = { $_.Name } }, @{ n = 'Quantidade'; e = { $_.Count } })

# ---------- Software ----------
$software = @($data.Apps | Sort-Object DisplayName, Version | ForEach-Object {
    [pscustomobject]@{
        Aplicativo   = $_.DisplayName
        Versao       = $_.Version
        Fabricante   = $_.Publisher
        Plataforma   = $_.Platform
        Dispositivos = $_.DeviceCount
    }
})
$topApps = @($data.Apps | Group-Object DisplayName | ForEach-Object {
    [pscustomobject]@{
        Aplicativo   = $_.Name
        Versoes      = $_.Count
        Dispositivos = ($_.Group | Measure-Object DeviceCount -Sum).Sum
    }
} | Sort-Object Dispositivos -Descending | Select-Object -First 30)

$watched = @()
if ($WatchList) {
    $watched = @(foreach ($a in ($data.Apps | Where-Object { $_.DisplayName -match $WatchList })) {
        foreach ($dev in @($data.AppDevices[$a.Id])) {
            if (-not $dev) { continue }
            [pscustomobject]@{
                Aplicativo  = $a.DisplayName
                Versao      = $a.Version
                Dispositivo = $dev.DeviceName
                Usuario     = $dev.UserPrincipalName
            }
        }
    })
    $watched = @($watched | Sort-Object Aplicativo, Dispositivo)
}

$summary = [ordered]@{
    'Dispositivos'                 = $hardware.Count
    'Modelos diferentes'           = $byModel.Count
    'Ainda em Windows 10'          = $win10.Count
    "Disco com -$LowDiskPercent% livre" = $lowDisk.Count
    'Aplicativos distintos'        = @($data.Apps | Select-Object -ExpandProperty DisplayName -Unique).Count
    'Apps em observação'           = $watched.Count
}

$OutputFolder = (New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false).FullName
$stamp   = Get-Date -Format 'yyyyMMdd-HHmm'
$hwCsv   = Join-Path $OutputFolder "inventario-hardware-$stamp.csv"
$swCsv   = Join-Path $OutputFolder "inventario-software-$stamp.csv"
$htmlPath = Join-Path $OutputFolder "inventario-$stamp.html"
$hardware | Export-Csv -Path $hwCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false
$software | Export-Csv -Path $swCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false

$title = 'Inventário de hardware e software'
if ($Demo) { $title = "[DEMO, dados fictícios] $title" }

New-HtmlReport -Title $title -Summary $summary -Path $htmlPath -Sections @(
    @{ Title = 'Aplicativos em observação'; Rows = $watched; Note = 'Acesso remoto fora do padrão da empresa e torrent são vetores comuns de invasão e vazamento. Confirme com o usuário e remova por política.' }
    @{ Title = 'Computadores em Windows 10'; Rows = ($win10 | Select-Object Dispositivo, Usuario, Modelo, Release, UltimaSync); Note = 'O suporte padrão terminou em 14/10/2025. Planeje upgrade para Windows 11 ou troca do equipamento.' }
    @{ Title = "Disco com menos de $LowDiskPercent% livre"; Rows = ($lowDisk | Select-Object Dispositivo, Usuario, Modelo, DiscoGB, LivreGB, LivrePct) }
    @{ Title = 'Dispositivos por modelo'; Rows = $byModel }
    @{ Title = 'Dispositivos por versão do Windows'; Rows = $byRelease }
    @{ Title = 'Aplicativos mais instalados'; Rows = $topApps; Note = 'A lista completa, com todas as versões, está no CSV de software.' }
)

Write-Host ''
foreach ($k in $summary.Keys) { Write-Host ('{0,-28} {1}' -f $k, $summary[$k]) }
Write-Host ''
Write-Host "CSV hardware: $hwCsv"
Write-Host "CSV software: $swCsv"
Write-Host "HTML        : $htmlPath"

[pscustomobject]@{ CsvHardware = $hwCsv; CsvSoftware = $swCsv; Html = $htmlPath }
