<#
.SYNOPSIS
    Auditoria de licenças Microsoft 365: licenças sobrando, contas desabilitadas com licença e usuários inativos.

.DESCRIPTION
    Lê as assinaturas e os usuários licenciados do tenant via Microsoft Graph e aponta onde a
    empresa está pagando por licença sem uso:
      - licenças compradas e não atribuídas
      - contas desabilitadas que ainda têm licença
      - usuários sem login há mais de N dias, ou que nunca fizeram login
    Se você informar uma tabela de preços, o relatório estima o desperdício mensal em R$.
    Somente leitura: nada é alterado no tenant.

.PARAMETER InactiveDays
    Dias sem login para considerar o usuário inativo. Padrão: 60.

.PARAMETER PriceTablePath
    CSV (separador ;) com as colunas SkuPartNumber e PrecoMensal. Veja precos-licencas.exemplo.csv.
    Use os preços que o cliente realmente paga (contrato/CSP), não a tabela pública.

.PARAMETER OutputFolder
    Pasta onde salvar CSVs e HTML. Padrão: .\relatorios

.PARAMETER Demo
    Usa dados fictícios, sem conectar a nenhum tenant.

.EXAMPLE
    .\Get-M365LicenseAudit.ps1 -Demo

.EXAMPLE
    .\Get-M365LicenseAudit.ps1 -InactiveDays 45 -PriceTablePath .\precos-cliente.csv

.NOTES
    Requer o módulo Microsoft.Graph:  Install-Module Microsoft.Graph -Scope CurrentUser
    Permissões Graph: Organization.Read.All, User.Read.All, AuditLog.Read.All
    A data do último login (signInActivity) exige Entra ID P1 ou superior (incluso no
    Microsoft 365 Business Premium). Sem P1 o relatório roda, mas só aponta contas
    desabilitadas com licença e licenças sobrando.
#>
[CmdletBinding()]
param(
    [ValidateRange(7, 365)]
    [int]$InactiveDays = 60,

    [string]$PriceTablePath,

    [string]$OutputFolder = (Join-Path -Path (Get-Location) -ChildPath 'relatorios'),

    [switch]$Demo
)

$ErrorActionPreference = 'Stop'
$ptBR = [System.Globalization.CultureInfo]::GetCultureInfo('pt-BR')

#region Funções auxiliares
function Format-Brl([double]$Value) { [string]::Format($ptBR, 'R$ {0:N2}', $Value) }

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
    $rnd = New-Object System.Random 7
    $skus = @(
        [pscustomobject]@{ SkuId = 'demo-1'; SkuPartNumber = 'SPB';                      Total = 40; Consumed = 37 }
        [pscustomobject]@{ SkuId = 'demo-2'; SkuPartNumber = 'O365_BUSINESS_ESSENTIALS'; Total = 30; Consumed = 22 }
        [pscustomobject]@{ SkuId = 'demo-3'; SkuPartNumber = 'EXCHANGESTANDARD';         Total = 10; Consumed = 10 }
        [pscustomobject]@{ SkuId = 'demo-4'; SkuPartNumber = 'POWER_BI_PRO';             Total = 8;  Consumed = 3 }
    )
    $first = 'Ana', 'Bruno', 'Carla', 'Diego', 'Elisa', 'Fabio', 'Gabriela', 'Heitor', 'Iris', 'Joao', 'Karina', 'Lucas', 'Marina', 'Nelson', 'Olivia'
    $last  = 'Souza', 'Lima', 'Mendes', 'Alves', 'Rocha', 'Nunes', 'Torres', 'Melo', 'Campos', 'Pires'
    $users = for ($i = 1; $i -le 55; $i++) {
        $f = $first[$rnd.Next($first.Count)]
        $l = $last[$rnd.Next($last.Count)]
        $roll = $rnd.Next(100)
        $lastSignIn = if ($roll -lt 8) { $null }
                      elseif ($roll -lt 22) { (Get-Date).AddDays(-$rnd.Next(61, 240)) }
                      else { (Get-Date).AddDays(-$rnd.Next(0, 20)) }
        $lic = switch ($rnd.Next(10)) { { $_ -lt 6 } { 'SPB'; break } { $_ -lt 9 } { 'O365_BUSINESS_ESSENTIALS'; break } default { 'EXCHANGESTANDARD' } }
        $skuNames = @($lic)
        if ($rnd.Next(10) -eq 0) { $skuNames += 'POWER_BI_PRO' }
        [pscustomobject]@{
            DisplayName = "$f $l"
            UPN         = ('{0}.{1}{2}@contoso.com.br' -f $f, $l, $i).ToLower()
            Enabled     = $rnd.Next(100) -ge 7
            SkuNames    = $skuNames
            LastSignIn  = $lastSignIn
            Created     = (Get-Date).AddDays(-$rnd.Next(120, 1500))
        }
    }
    # Preços fictícios, apenas para a demonstração.
    $prices = @{ SPB = 140.0; O365_BUSINESS_ESSENTIALS = 30.0; EXCHANGESTANDARD = 25.0; POWER_BI_PRO = 70.0 }
    @{ Skus = $skus; Users = @($users); Prices = $prices; SignInAvailable = $true }
}

function Get-GraphData {
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
        throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement
    if (-not (Get-MgContext)) {
        Connect-MgGraph -Scopes 'Organization.Read.All', 'User.Read.All', 'AuditLog.Read.All' -NoWelcome
    }

    $skus = Get-MgSubscribedSku -All | ForEach-Object {
        [pscustomobject]@{
            SkuId         = [string]$_.SkuId
            SkuPartNumber = $_.SkuPartNumber
            Total         = [int]$_.PrepaidUnits.Enabled
            Consumed      = [int]$_.ConsumedUnits
        }
    }
    $skuName = @{}
    foreach ($s in $skus) { $skuName[$s.SkuId] = $s.SkuPartNumber }

    $props  = @('id', 'displayName', 'userPrincipalName', 'accountEnabled', 'assignedLicenses', 'createdDateTime', 'signInActivity')
    $signIn = $true
    try {
        $raw = Get-MgUser -All -Property $props
    }
    catch {
        Write-Warning 'Sem acesso ao último login (signInActivity): requer Entra ID P1 e AuditLog.Read.All. Seguindo sem essa informação.'
        $signIn = $false
        $raw = Get-MgUser -All -Property ($props | Where-Object { $_ -ne 'signInActivity' })
    }

    $users = foreach ($u in $raw) {
        if (-not $u.AssignedLicenses -or @($u.AssignedLicenses).Count -eq 0) { continue }
        $lastSeen = $null
        if ($signIn -and $u.SignInActivity) {
            $lastSeen = @($u.SignInActivity.LastSignInDateTime, $u.SignInActivity.LastNonInteractiveSignInDateTime) |
                Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1
        }
        [pscustomobject]@{
            DisplayName = $u.DisplayName
            UPN         = $u.UserPrincipalName
            Enabled     = [bool]$u.AccountEnabled
            SkuNames    = @($u.AssignedLicenses | ForEach-Object {
                              $n = $skuName[[string]$_.SkuId]; if ($n) { $n } else { [string]$_.SkuId } })
            LastSignIn  = $lastSeen
            Created     = $u.CreatedDateTime
        }
    }
    @{ Skus = @($skus); Users = @($users); Prices = @{}; SignInAvailable = $signIn }
}
#endregion

$data = if ($Demo) { New-DemoData } else { Get-GraphData }

if ($PriceTablePath) {
    Import-Csv -Path $PriceTablePath -Delimiter ';' | ForEach-Object {
        $v = ([string]$_.PrecoMensal) -replace '[^\d,\.]', ''
        if ($v -match ',') { $v = $v.Replace('.', '').Replace(',', '.') }
        if ($v) { $data.Prices[$_.SkuPartNumber.Trim()] = [double]::Parse($v, [System.Globalization.CultureInfo]::InvariantCulture) }
    }
}
$prices    = $data.Prices
$hasPrices = $prices.Count -gt 0

# Assinaturas gratuitas/virais (ex.: FLOW_FREE) vêm com 10.000 unidades e distorceriam os totais.
$paidSkus = @($data.Skus | Where-Object { $_.Total -gt 0 -and $_.Total -lt 10000 })

$freeCost = 0.0
$skuRows = foreach ($s in ($paidSkus | Sort-Object SkuPartNumber)) {
    $free = $s.Total - $s.Consumed
    $row = [ordered]@{ Licenca = $s.SkuPartNumber; Compradas = $s.Total; EmUso = $s.Consumed; Livres = $free }
    if ($hasPrices) {
        $p = $prices[$s.SkuPartNumber]
        $cost = if ($p -and $free -gt 0) { $p * $free } else { 0.0 }
        $freeCost += $cost
        $row.CustoLivresMes = if ($cost) { Format-Brl $cost } else { '' }
    }
    [pscustomobject]$row
}

$cutoff   = (Get-Date).AddDays(-$InactiveDays)
$userCost = 0.0
$flagged = foreach ($u in $data.Users) {
    $issue = $null
    if (-not $u.Enabled) {
        $issue = 'Conta desabilitada com licença'
    }
    elseif ($data.SignInAvailable) {
        if (-not $u.LastSignIn) {
            if ($u.Created -and ([datetime]$u.Created) -lt $cutoff) { $issue = 'Nunca fez login' }
        }
        elseif (([datetime]$u.LastSignIn) -lt $cutoff) {
            $issue = 'Sem login há {0} dias' -f [int]((Get-Date) - [datetime]$u.LastSignIn).TotalDays
        }
    }
    if (-not $issue) { continue }

    $row = [ordered]@{
        Usuario     = $u.DisplayName
        Email       = $u.UPN
        Situacao    = $issue
        UltimoLogin = if ($u.LastSignIn) { ([datetime]$u.LastSignIn).ToString('dd/MM/yyyy') } else { '' }
        Licencas    = $u.SkuNames -join ', '
    }
    if ($hasPrices) {
        $cost = 0.0
        foreach ($n in $u.SkuNames) { if ($prices[$n]) { $cost += $prices[$n] } }
        $userCost += $cost
        $row.CustoMes = Format-Brl $cost
    }
    [pscustomobject]$row
}
$flagged = @($flagged | Sort-Object Situacao, Usuario)

$summary = [ordered]@{
    'Licenças compradas'        = [int]($paidSkus | Measure-Object -Property Total -Sum).Sum
    'Licenças livres'           = [int]($paidSkus | ForEach-Object { [math]::Max(0, $_.Total - $_.Consumed) } | Measure-Object -Sum).Sum
    'Usuários licenciados'      = @($data.Users).Count
    'Desabilitados com licença' = @($flagged | Where-Object { $_.Situacao -eq 'Conta desabilitada com licença' }).Count
    "Inativos (+$InactiveDays dias)" = @($flagged | Where-Object { $_.Situacao -ne 'Conta desabilitada com licença' }).Count
}
if ($hasPrices) {
    $label = if ($Demo) { 'Desperdício/mês (preços fictícios)' } else { 'Desperdício estimado/mês' }
    $summary[$label] = Format-Brl ($freeCost + $userCost)
}

$OutputFolder = (New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false).FullName
$stamp    = Get-Date -Format 'yyyyMMdd-HHmm'
$skuCsv   = Join-Path $OutputFolder "licencas-produtos-$stamp.csv"
$userCsv  = Join-Path $OutputFolder "licencas-usuarios-revisar-$stamp.csv"
$htmlPath = Join-Path $OutputFolder "licencas-auditoria-$stamp.html"

@($skuRows) | Export-Csv -Path $skuCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false
$flagged    | Export-Csv -Path $userCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false

$userNote = if ($data.SignInAvailable) {
    'Antes de remover: confirme com o gestor (férias, afastamento, contas de serviço/sala).'
} else {
    'Sem dados de último login neste tenant (requer Entra ID P1). Só contas desabilitadas foram avaliadas.'
}

$title = 'Auditoria de licenças Microsoft 365'
if ($Demo) { $title = "[DEMO, dados fictícios] $title" }

New-HtmlReport -Title $title -Summary $summary -Path $htmlPath -Sections @(
    @{ Title = 'Licenças por produto'; Rows = $skuRows; Note = 'Licenças livres podem ser reduzidas na próxima renovação ou reaproveitadas em novas contratações.' }
    @{ Title = 'Usuários com licença para revisar'; Rows = $flagged; Note = $userNote }
)

Write-Host ''
foreach ($k in $summary.Keys) { Write-Host ('{0,-36} {1}' -f $k, $summary[$k]) }
Write-Host ''
Write-Host "CSV produtos : $skuCsv"
Write-Host "CSV usuários : $userCsv"
Write-Host "HTML         : $htmlPath"

[pscustomobject]@{ CsvProdutos = $skuCsv; CsvUsuarios = $userCsv; Html = $htmlPath }
