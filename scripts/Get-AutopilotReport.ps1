<#
.SYNOPSIS
    Relatório do Windows Autopilot: dispositivos registrados, perfil atribuído, matrícula e lacunas.

.DESCRIPTION
    Cruza os dispositivos registrados no Autopilot com os dispositivos Windows gerenciados pelo Intune
    (pelo número de série) e aponta:
      - registrados SEM perfil de implantação atribuído (o Autopilot não vai rodar no próximo reset)
      - registrados que nunca foram matriculados (estoque, equipamento perdido ou registro órfão)
      - computadores Windows da empresa no Intune SEM registro no Autopilot
        (se forem formatados, não voltam sozinhos para a configuração da empresa)
      - registros sem Group Tag (quando o tenant usa Group Tag para direcionar perfis)
    Somente leitura: nada é alterado no tenant.

.PARAMETER OutputFolder
    Pasta do CSV e do HTML. Padrão: .\relatorios

.PARAMETER Demo
    Usa dados fictícios, sem conectar a nenhum tenant.

.EXAMPLE
    .\Get-AutopilotReport.ps1 -Demo

.NOTES
    Requer o módulo Microsoft.Graph:  Install-Module Microsoft.Graph -Scope CurrentUser
    Permissões Graph: DeviceManagementServiceConfig.Read.All, DeviceManagementManagedDevices.Read.All
    Para registrar os que faltam, use Import-AutopilotDevice.ps1.
#>
[CmdletBinding()]
param(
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

function New-DemoData {
    $rnd = New-Object System.Random 3
    $models = @(@('Dell Inc.', 'Latitude 5440'), @('LENOVO', 'ThinkPad E14 Gen 5'), @('HP', 'ProBook 440 G9'))
    $tags = 'MATRIZ', 'MATRIZ', 'FILIAL-SP', 'FILIAL-BH', ''
    $autopilot = for ($i = 1; $i -le 45; $i++) {
        $m = $models[$rnd.Next($models.Count)]
        $roll = $rnd.Next(100)
        [pscustomobject]@{
            SerialNumber                        = 'SN{0:D6}' -f $i
            Manufacturer                        = $m[0]
            Model                               = $m[1]
            GroupTag                            = $tags[$rnd.Next($tags.Count)]
            EnrollmentState                     = if ($roll -lt 12) { 'notContacted' } else { 'enrolled' }
            DeploymentProfileAssignmentStatus   = if ($roll -ge 12 -and $roll -lt 20) { 'notAssigned' } else { 'assignedUnkownSyncState' }
            LastContactedDateTime               = if ($roll -lt 12) { $null } else { (Get-Date).AddDays(-$rnd.Next(1, 300)) }
            UserPrincipalName                   = ''
        }
    }
    $managed = for ($i = 1; $i -le 46; $i++) {
        # Os 39 primeiros existem nos dois lados; os 7 últimos só no Intune.
        $serial = if ($i -le 39) { 'SN{0:D6}' -f ($i + 5) } else { 'SN9{0:D5}' -f $i }
        $m = $models[$rnd.Next($models.Count)]
        [pscustomobject]@{
            DeviceName = 'NB-{0:D3}' -f $i; SerialNumber = $serial; UserPrincipalName = 'usuario{0:D2}@contoso.com.br' -f $i
            Manufacturer = $m[0]; Model = $m[1]; OperatingSystem = 'Windows'; ManagedDeviceOwnerType = 'company'
            EnrolledDateTime = (Get-Date).AddDays(-$rnd.Next(30, 900))
        }
    }
    @{ Autopilot = @($autopilot); Managed = @($managed) }
}

function Get-GraphData {
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.DeviceManagement.Enrollment)) {
        throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.DeviceManagement, Microsoft.Graph.DeviceManagement.Enrollment
    if (-not (Get-MgContext)) {
        Connect-MgGraph -Scopes 'DeviceManagementServiceConfig.Read.All', 'DeviceManagementManagedDevices.Read.All' -NoWelcome
    }
    $autopilot = @(Get-MgDeviceManagementWindowsAutopilotDeviceIdentity -All | ForEach-Object {
        [pscustomobject]@{
            SerialNumber                      = $_.SerialNumber
            Manufacturer                      = $_.Manufacturer
            Model                             = $_.Model
            GroupTag                          = $_.GroupTag
            EnrollmentState                   = [string]$_.EnrollmentState
            DeploymentProfileAssignmentStatus = [string]$_.DeploymentProfileAssignmentStatus
            LastContactedDateTime             = $_.LastContactedDateTime
            UserPrincipalName                 = $_.UserPrincipalName
        }
    })
    $managed = @(Get-MgDeviceManagementManagedDevice -All -Filter "operatingSystem eq 'Windows'" `
        -Property 'deviceName', 'serialNumber', 'userPrincipalName', 'manufacturer', 'model', 'operatingSystem', 'managedDeviceOwnerType', 'enrolledDateTime')
    @{ Autopilot = $autopilot; Managed = $managed }
}

function Format-Date($Value) {
    if (-not $Value) { return '' }
    $d = [datetime]$Value
    if ($d.Year -lt 2000) { return '' }   # o Graph devolve 01/01/0001 quando não há data
    $d.ToString('dd/MM/yyyy')
}
#endregion

$data = if ($Demo) { New-DemoData } else { Get-GraphData }

$apSerials = @{}
foreach ($a in $data.Autopilot) { if ($a.SerialNumber) { $apSerials[$a.SerialNumber.Trim().ToUpper()] = $true } }
$managedBySerial = @{}
foreach ($m in $data.Managed) { if ($m.SerialNumber) { $managedBySerial[$m.SerialNumber.Trim().ToUpper()] = $m } }

$rows = @($(foreach ($a in $data.Autopilot) {
    $profileOk = $a.DeploymentProfileAssignmentStatus -like 'assigned*'
    $md = $managedBySerial[[string]$a.SerialNumber.Trim().ToUpper()]
    [pscustomobject]@{
        Serie          = $a.SerialNumber
        Modelo         = ('{0} {1}' -f $a.Manufacturer, $a.Model).Trim()
        GroupTag       = $a.GroupTag
        Perfil         = if ($profileOk) { 'Atribuído' } else { "Não atribuído ($($a.DeploymentProfileAssignmentStatus))" }
        Matricula      = if ($a.EnrollmentState -eq 'enrolled') { 'Matriculado' } elseif ($a.EnrollmentState -eq 'notContacted') { 'Nunca matriculado' } else { $a.EnrollmentState }
        UltimoContato  = Format-Date $a.LastContactedDateTime
        NoIntune       = if ($md) { $md.DeviceName } else { '' }
        Usuario        = if ($md) { $md.UserPrincipalName } else { $a.UserPrincipalName }
    }
}) | Sort-Object Serie)

$noProfile   = @($rows | Where-Object { $_.Perfil -ne 'Atribuído' })
$neverEnroll = @($rows | Where-Object { $_.Matricula -eq 'Nunca matriculado' })
$noTag       = @($rows | Where-Object { -not $_.GroupTag })
$notRegistered = @($data.Managed | Where-Object {
        [string]$_.ManagedDeviceOwnerType -eq 'company' -and $_.SerialNumber -and -not $apSerials[$_.SerialNumber.Trim().ToUpper()]
    } | ForEach-Object {
        [pscustomobject]@{
            Dispositivo = $_.DeviceName
            Serie       = $_.SerialNumber
            Modelo      = ('{0} {1}' -f $_.Manufacturer, $_.Model).Trim()
            Usuario     = $_.UserPrincipalName
            Matriculado = Format-Date $_.EnrolledDateTime
        }
    } | Sort-Object Dispositivo)
$byTag = @($rows | Group-Object { if ($_.GroupTag) { $_.GroupTag } else { '(sem tag)' } } | Sort-Object Count -Descending |
           Select-Object @{ n = 'GroupTag'; e = { $_.Name } }, @{ n = 'Quantidade'; e = { $_.Count } })

$summary = [ordered]@{
    'Registrados no Autopilot'   = $rows.Count
    'Sem perfil atribuído'       = $noProfile.Count
    'Nunca matriculados'         = $neverEnroll.Count
    'Windows sem registro'       = $notRegistered.Count
    'Sem Group Tag'              = $noTag.Count
}

$OutputFolder = (New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false).FullName
$stamp    = Get-Date -Format 'yyyyMMdd-HHmm'
$csvPath  = Join-Path $OutputFolder "autopilot-$stamp.csv"
$gapCsv   = Join-Path $OutputFolder "autopilot-sem-registro-$stamp.csv"
$htmlPath = Join-Path $OutputFolder "autopilot-$stamp.html"
$rows          | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false
$notRegistered | Export-Csv -Path $gapCsv  -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false

$title = 'Relatório Windows Autopilot'
if ($Demo) { $title = "[DEMO, dados fictícios] $title" }

New-HtmlReport -Title $title -Summary $summary -Path $htmlPath -Sections @(
    @{ Title = 'Registrados sem perfil de implantação'; Rows = $noProfile; Note = 'Sem perfil, o equipamento cai na configuração padrão do Windows (OOBE) e não entra sozinho no ambiente da empresa. Confira a atribuição do grupo do perfil.' }
    @{ Title = 'Computadores Windows da empresa sem registro no Autopilot'; Rows = $notRegistered; Note = 'Se forem formatados, não voltam sozinhos para a configuração da empresa. Colete o hash e importe com Import-AutopilotDevice.ps1.' }
    @{ Title = 'Registrados que nunca foram matriculados'; Rows = ($neverEnroll | Select-Object Serie, Modelo, GroupTag, Perfil); Note = 'Equipamento em estoque, extraviado ou registro de máquina já descartada. Confira com o patrimônio.' }
    @{ Title = 'Registros por Group Tag'; Rows = $byTag }
)

Write-Host ''
foreach ($k in $summary.Keys) { Write-Host ('{0,-26} {1}' -f $k, $summary[$k]) }
Write-Host ''
Write-Host "CSV autopilot    : $csvPath"
Write-Host "CSV sem registro : $gapCsv"
Write-Host "HTML             : $htmlPath"

[pscustomobject]@{ Csv = $csvPath; CsvSemRegistro = $gapCsv; Html = $htmlPath }
