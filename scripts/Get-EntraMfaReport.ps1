<#
.SYNOPSIS
    Relatório de MFA e segurança de contas no Entra ID: quem está sem MFA, quem usa só SMS
    e quais convidados estão esquecidos.

.DESCRIPTION
    Avalia as contas habilitadas do tenant e aponta, por ordem de gravidade:
      1. Administradores sem MFA (crítico)
      2. Usuários sem MFA registrado
      3. Usuários cujo MFA é só SMS, ligação ou e-mail (vulnerável a SIM swap e phishing)
      4. Convidados (B2B) sem login há N dias ou que nunca aceitaram o convite
    E mostra a proteção geral do tenant: Padrões de Segurança e políticas de Acesso Condicional ativas.
    Somente leitura: nada é alterado no tenant.

.PARAMETER GuestInactiveDays
    Dias sem login para considerar um convidado esquecido. Padrão: 90.

.PARAMETER OutputFolder
    Pasta do CSV e do HTML. Padrão: .\relatorios

.PARAMETER Demo
    Usa dados fictícios, sem conectar a nenhum tenant.

.EXAMPLE
    .\Get-EntraMfaReport.ps1 -Demo

.EXAMPLE
    .\Get-EntraMfaReport.ps1 -GuestInactiveDays 60

.NOTES
    Requer o módulo Microsoft.Graph:  Install-Module Microsoft.Graph -Scope CurrentUser
    Permissões Graph: AuditLog.Read.All, UserAuthenticationMethod.Read.All, User.Read.All, Policy.Read.All
    O relatório de registro de métodos e o último login exigem Entra ID P1 ou superior
    (incluso no Microsoft 365 Business Premium).
#>
[CmdletBinding()]
param(
    [ValidateRange(7, 730)]
    [int]$GuestInactiveDays = 90,

    [string]$OutputFolder = (Join-Path -Path (Get-Location) -ChildPath 'relatorios'),

    [switch]$Demo
)

$ErrorActionPreference = 'Stop'

# Métodos que contam como MFA "fraco": dependem de telefone ou e-mail.
$weakMethods = 'mobilePhone', 'alternateMobilePhone', 'officePhone', 'email'

$methodNames = @{
    microsoftAuthenticatorPush       = 'Authenticator (push)'
    microsoftAuthenticatorPasswordless = 'Authenticator (sem senha)'
    softwareOneTimePasscode          = 'App de código (TOTP)'
    hardwareOneTimePasscode          = 'Token físico'
    windowsHelloForBusiness          = 'Windows Hello'
    fido2                            = 'Chave FIDO2'
    passKeyDeviceBound               = 'Passkey'
    passKeyDeviceBoundAuthenticator  = 'Passkey (Authenticator)'
    mobilePhone                      = 'SMS/ligação'
    alternateMobilePhone             = 'Telefone alternativo'
    officePhone                      = 'Telefone fixo'
    email                            = 'E-mail'
    temporaryAccessPass              = 'Passe temporário'
}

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
    $rnd = New-Object System.Random 5
    $first = 'Ana', 'Bruno', 'Carla', 'Diego', 'Elisa', 'Fabio', 'Gabriela', 'Heitor', 'Iris', 'Joao', 'Karina', 'Lucas', 'Marina', 'Nelson'
    $last  = 'Souza', 'Lima', 'Mendes', 'Alves', 'Rocha', 'Nunes', 'Torres', 'Melo', 'Campos', 'Pires'
    $profiles = @(
        @(), @(), @('mobilePhone'), @('mobilePhone'), @('email'),
        @('microsoftAuthenticatorPush'), @('microsoftAuthenticatorPush', 'mobilePhone'),
        @('microsoftAuthenticatorPush', 'softwareOneTimePasscode'), @('windowsHelloForBusiness', 'microsoftAuthenticatorPush'),
        @('microsoftAuthenticatorPush'), @('microsoftAuthenticatorPush', 'mobilePhone'), @('fido2', 'microsoftAuthenticatorPush')
    )
    $members = for ($i = 1; $i -le 60; $i++) {
        $methods = $profiles[$rnd.Next($profiles.Count)]
        $mfa = @($methods).Count -gt 0
        [pscustomobject]@{
            DisplayName       = '{0} {1}' -f $first[$rnd.Next($first.Count)], $last[$rnd.Next($last.Count)]
            UserPrincipalName = 'usuario{0:D2}@contoso.com.br' -f $i
            IsAdmin           = $i -le 5
            IsMfaRegistered   = $mfa
            Methods           = @($methods)
            DefaultMethod     = if ($mfa) { @($methods)[0] } else { '' }
        }
    }
    # Três administradores corretos e dois problemáticos, para o exemplo ficar realista.
    foreach ($ix in 0, 2, 4) {
        $members[$ix].IsMfaRegistered = $true
        $members[$ix].Methods = @('microsoftAuthenticatorPush', 'fido2')
        $members[$ix].DefaultMethod = 'microsoftAuthenticatorPush'
    }
    $members[1].IsMfaRegistered = $false; $members[1].Methods = @(); $members[1].DefaultMethod = ''
    $members[3].IsMfaRegistered = $true;  $members[3].Methods = @('mobilePhone'); $members[3].DefaultMethod = 'mobilePhone'

    $guests = for ($i = 1; $i -le 12; $i++) {
        $roll = $rnd.Next(100)
        [pscustomobject]@{
            DisplayName = "Convidado $i"
            Mail        = 'contato{0}@fornecedor{1}.com.br' -f $i, $rnd.Next(1, 4)
            State       = if ($roll -lt 15) { 'PendingAcceptance' } else { 'Accepted' }
            Created     = (Get-Date).AddDays(-$rnd.Next(100, 900))
            LastSignIn  = if ($roll -lt 15) { $null } elseif ($roll -lt 55) { (Get-Date).AddDays(-$rnd.Next(120, 600)) } else { (Get-Date).AddDays(-$rnd.Next(1, 60)) }
        }
    }
    @{ Members = @($members); Guests = @($guests); SecurityDefaults = $false; CaPolicies = 2 }
}

function Get-GraphData {
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Reports)) {
        throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.Reports, Microsoft.Graph.Users,
                  Microsoft.Graph.Identity.SignIns
    if (-not (Get-MgContext)) {
        Connect-MgGraph -Scopes 'AuditLog.Read.All', 'UserAuthenticationMethod.Read.All', 'User.Read.All', 'Policy.Read.All' -NoWelcome
    }

    # Só contas habilitadas entram no relatório.
    $enabled = @{}
    Get-MgUser -All -Filter 'accountEnabled eq true' -Property 'id' | ForEach-Object { $enabled[$_.Id] = $true }

    try {
        $registration = @(Get-MgReportAuthenticationMethodUserRegistrationDetail -All)
    }
    catch {
        throw "Não foi possível ler o registro de métodos de autenticação. Requer Entra ID P1 e AuditLog.Read.All. Detalhe: $($_.Exception.Message)"
    }
    $members = foreach ($r in $registration) {
        if ([string]$r.UserType -ne 'member' -or -not $enabled[$r.Id]) { continue }
        [pscustomobject]@{
            DisplayName       = $r.UserDisplayName
            UserPrincipalName = $r.UserPrincipalName
            IsAdmin           = [bool]$r.IsAdmin
            IsMfaRegistered   = [bool]$r.IsMfaRegistered
            Methods           = @($r.MethodsRegistered)
            DefaultMethod     = [string]$r.DefaultMfaMethod
        }
    }

    $guests = @(Get-MgUser -All -Filter "userType eq 'Guest' and accountEnabled eq true" `
        -Property 'displayName', 'mail', 'externalUserState', 'createdDateTime', 'signInActivity' | ForEach-Object {
        $last = @($_.SignInActivity.LastSignInDateTime, $_.SignInActivity.LastNonInteractiveSignInDateTime) |
                Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1
        [pscustomobject]@{
            DisplayName = $_.DisplayName
            Mail        = $_.Mail
            State       = [string]$_.ExternalUserState
            Created     = $_.CreatedDateTime
            LastSignIn  = $last
        }
    })

    $secDefaults = [bool](Get-MgPolicyIdentitySecurityDefaultEnforcementPolicy).IsEnabled
    $caPolicies = 0
    try { $caPolicies = @(Get-MgIdentityConditionalAccessPolicy -All | Where-Object { [string]$_.State -eq 'enabled' }).Count }
    catch { Write-Warning "Não foi possível ler o Acesso Condicional: $($_.Exception.Message)" }

    @{ Members = @($members); Guests = $guests; SecurityDefaults = $secDefaults; CaPolicies = $caPolicies }
}
#endregion

$data = if ($Demo) { New-DemoData } else { Get-GraphData }

function ConvertTo-MethodText([string[]]$Methods) {
    $list = @($Methods | Where-Object { $_ -and $_ -ne 'password' } | ForEach-Object { if ($methodNames[$_]) { $methodNames[$_] } else { $_ } })
    if ($list.Count) { $list -join ', ' } else { 'nenhum' }
}

$rows = foreach ($u in $data.Members) {
    $methods = @($u.Methods | Where-Object { $_ -and $_ -ne 'password' })
    $strong  = @($methods | Where-Object { $_ -notin $weakMethods })
    $status = if (-not $u.IsMfaRegistered -or $methods.Count -eq 0) { 'Sem MFA' }
              elseif ($strong.Count -eq 0) { 'MFA fraco' }
              else { 'OK' }
    [pscustomobject]@{
        Usuario  = $u.DisplayName
        Email    = $u.UserPrincipalName
        Admin    = if ($u.IsAdmin) { 'Sim' } else { 'Não' }
        Situacao = $status
        Metodos  = ConvertTo-MethodText $methods
        Padrao   = if ($u.DefaultMethod -and $methodNames[$u.DefaultMethod]) { $methodNames[$u.DefaultMethod] } else { $u.DefaultMethod }
    }
}
$rows = @($rows | Sort-Object @{ e = { $_.Admin -eq 'Sim' }; Descending = $true }, Situacao, Usuario)

$adminRisk = @($rows | Where-Object { $_.Admin -eq 'Sim' -and $_.Situacao -ne 'OK' })
$noMfa     = @($rows | Where-Object { $_.Admin -eq 'Não' -and $_.Situacao -eq 'Sem MFA' })
$weakMfa   = @($rows | Where-Object { $_.Admin -eq 'Não' -and $_.Situacao -eq 'MFA fraco' })

$cutoff = (Get-Date).AddDays(-$GuestInactiveDays)
$staleGuests = @(foreach ($g in $data.Guests) {
    $reason = if ($g.State -eq 'PendingAcceptance') { 'Convite nunca aceito' }
              elseif (-not $g.LastSignIn) { if ($g.Created -and [datetime]$g.Created -lt $cutoff) { 'Nunca fez login' } }
              elseif ([datetime]$g.LastSignIn -lt $cutoff) { 'Sem login há {0} dias' -f [int]((Get-Date) - [datetime]$g.LastSignIn).TotalDays }
    if (-not $reason) { continue }
    [pscustomobject]@{
        Convidado   = $g.DisplayName
        Email       = $g.Mail
        Situacao    = $reason
        CriadoEm    = if ($g.Created) { ([datetime]$g.Created).ToString('dd/MM/yyyy') } else { '' }
        UltimoLogin = if ($g.LastSignIn) { ([datetime]$g.LastSignIn).ToString('dd/MM/yyyy') } else { '' }
    }
})

$total = $rows.Count
$ok    = @($rows | Where-Object Situacao -eq 'OK').Count
$summary = [ordered]@{
    'Contas avaliadas'         = $total
    'Com MFA forte'            = if ($total) { '{0} ({1}%)' -f $ok, [math]::Round(100 * $ok / $total) } else { '0' }
    'Admins em risco'          = $adminRisk.Count
    'Usuários sem MFA'         = $noMfa.Count
    'MFA só SMS/e-mail'        = $weakMfa.Count
    'Convidados esquecidos'    = $staleGuests.Count
    'Padrões de Segurança'     = if ($data.SecurityDefaults) { 'Ativos' } else { 'Desativados' }
    'Acesso Condicional ativo' = "$($data.CaPolicies) política(s)"
}

$tenantNote = if (-not $data.SecurityDefaults -and $data.CaPolicies -eq 0) {
    'ATENÇÃO: sem Padrões de Segurança e sem Acesso Condicional, nada obriga o uso de MFA neste tenant.'
} else { $null }

$OutputFolder = (New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false).FullName
$stamp    = Get-Date -Format 'yyyyMMdd-HHmm'
$csvPath  = Join-Path $OutputFolder "mfa-usuarios-$stamp.csv"
$htmlPath = Join-Path $OutputFolder "mfa-seguranca-$stamp.html"
$rows | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false

$title = 'Relatório de MFA e segurança de contas'
if ($Demo) { $title = "[DEMO, dados fictícios] $title" }

New-HtmlReport -Title $title -Summary $summary -Path $htmlPath -Sections @(
    @{ Title = 'Administradores sem MFA forte'; Rows = $adminRisk; Note = (@('Prioridade máxima: uma conta de administrador invadida compromete o tenant inteiro.', $tenantNote) | Where-Object { $_ }) -join ' ' }
    @{ Title = 'Usuários sem MFA'; Rows = $noMfa; Note = 'Exija o registro com Acesso Condicional ou Padrões de Segurança.' }
    @{ Title = 'Usuários com MFA só por SMS, ligação ou e-mail'; Rows = $weakMfa; Note = 'Funciona, mas é vulnerável a clonagem de chip (SIM swap) e phishing. Migre para o Microsoft Authenticator.' }
    @{ Title = "Convidados sem uso há mais de $GuestInactiveDays dias"; Rows = $staleGuests; Note = 'Contas de fornecedores e parceiros que ninguém usa mais continuam com acesso aos arquivos compartilhados.' }
)

Write-Host ''
foreach ($k in $summary.Keys) { Write-Host ('{0,-26} {1}' -f $k, $summary[$k]) }
if ($tenantNote) { Write-Host $tenantNote -ForegroundColor Red }
Write-Host ''
Write-Host "CSV : $csvPath"
Write-Host "HTML: $htmlPath"

[pscustomobject]@{ Csv = $csvPath; Html = $htmlPath }
