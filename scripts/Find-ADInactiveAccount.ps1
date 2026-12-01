<#
.SYNOPSIS
    Encontra usuários e computadores inativos no Active Directory local e, opcionalmente, desabilita e move.

.DESCRIPTION
    Padrão: SOMENTE RELATÓRIO. Lista contas habilitadas sem logon há mais de N dias
    (ou que nunca fizeram logon e foram criadas antes disso) e exporta CSV.

    Com -Disable, desabilita cada conta, registra o motivo e a data na descrição e,
    se informado, move para a OU de quarentena (-MoveToOU). Pede confirmação; use -WhatIf antes.

    Proteções:
      - ignora Administrator, Guest e krbtgt (RIDs 500-502)
      - ignora controladores de domínio
      - ignora contas que batem com -ExcludePattern (padrão: svc_, srv_, adm_, sql_, backup_)
        e as listadas em -Exclude

    Observação: LastLogonDate vem de lastLogonTimestamp, que replica com atraso de até ~14 dias.
    Por isso não use limites menores que 30 dias.

.PARAMETER InactiveDays
    Dias sem logon. Padrão: 90.
.PARAMETER Scope
    Usuarios, Computadores ou Ambos. Padrão: Ambos.
.PARAMETER SearchBase
    OU onde procurar (DN). Padrão: domínio inteiro.
.PARAMETER Exclude
    sAMAccountNames a ignorar.
.PARAMETER ExcludePattern
    Regex de sAMAccountName a ignorar (contas de serviço). Passe '' para não usar.
.PARAMETER Disable
    Desabilita as contas encontradas.
.PARAMETER MoveToOU
    DN da OU de quarentena para onde mover as contas desabilitadas (exige -Disable).
.PARAMETER OutputFolder
    Pasta do CSV. Padrão: .\relatorios

.EXAMPLE
    .\Find-ADInactiveAccount.ps1 -InactiveDays 120
    Só relatório.

.EXAMPLE
    .\Find-ADInactiveAccount.ps1 -Scope Usuarios -Disable -MoveToOU 'OU=Quarentena,DC=contoso,DC=local' -WhatIf

.NOTES
    Requer RSAT / módulo ActiveDirectory e permissão de leitura no domínio
    (para -Disable/-MoveToOU, permissão delegada nas OUs envolvidas).
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [ValidateRange(30, 3650)]
    [int]$InactiveDays = 90,

    [ValidateSet('Usuarios', 'Computadores', 'Ambos')]
    [string]$Scope = 'Ambos',

    [string]$SearchBase,

    [string[]]$Exclude = @(),

    [string]$ExcludePattern = '^(svc|srv|adm|sql|backup)[-_.]',

    [switch]$Disable,

    [string]$MoveToOU,

    [string]$OutputFolder = (Join-Path -Path (Get-Location) -ChildPath 'relatorios')
)

$ErrorActionPreference = 'Stop'

if ($MoveToOU -and -not $Disable) { throw '-MoveToOU exige -Disable.' }
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    throw 'Módulo ActiveDirectory não encontrado. Instale o RSAT: Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0'
}
Import-Module ActiveDirectory
if ($MoveToOU) { Get-ADOrganizationalUnit -Identity $MoveToOU | Out-Null }   # falha cedo se a OU não existir

$now    = Get-Date
$cutoff = $now.AddDays(-$InactiveDays)
$query  = @{ Filter = 'Enabled -eq $true' }
if ($SearchBase) { $query.SearchBase = $SearchBase }

function Test-Candidate($obj) {
    if ($obj.SID.Value -match '-50[0-2]$') { return $false }
    if ($obj.SamAccountName -in $Exclude -or $obj.SamAccountName.TrimEnd('$') -in $Exclude) { return $false }
    if ($ExcludePattern -and $obj.SamAccountName -match $ExcludePattern) { return $false }
    if ($obj.whenCreated -ge $cutoff) { return $false }
    return (-not $obj.LastLogonDate -or $obj.LastLogonDate -lt $cutoff)
}

function ConvertTo-Row($obj, [string]$Kind, [string]$Extra) {
    [pscustomobject]@{
        Tipo              = $Kind
        Nome              = $obj.Name
        Login             = $obj.SamAccountName
        UltimoLogon       = if ($obj.LastLogonDate) { $obj.LastLogonDate.ToString('dd/MM/yyyy') } else { 'Nunca' }
        DiasInativo       = if ($obj.LastLogonDate) { [int]($now - $obj.LastLogonDate).TotalDays } else { $null }
        CriadoEm          = $obj.whenCreated.ToString('dd/MM/yyyy')
        Detalhe           = $Extra
        OU                = ($obj.DistinguishedName -split '(?<!\\),', 2)[1]
        Descricao         = $obj.Description
        Acao              = 'Somente relatório'
        DistinguishedName = $obj.DistinguishedName
    }
}

$found = New-Object System.Collections.Generic.List[object]

if ($Scope -in 'Usuarios', 'Ambos') {
    Get-ADUser @query -Properties LastLogonDate, whenCreated, Description, PasswordNeverExpires |
        Where-Object { Test-Candidate $_ } |
        ForEach-Object { $found.Add((ConvertTo-Row $_ 'Usuário' $(if ($_.PasswordNeverExpires) { 'Senha nunca expira' } else { '' }))) }
}
if ($Scope -in 'Computadores', 'Ambos') {
    # PrimaryGroupID 516 = DC, 521 = RODC
    Get-ADComputer @query -Properties LastLogonDate, whenCreated, Description, OperatingSystem, PrimaryGroupID |
        Where-Object { $_.PrimaryGroupID -notin 516, 521 -and (Test-Candidate $_) } |
        ForEach-Object { $found.Add((ConvertTo-Row $_ 'Computador' $_.OperatingSystem)) }
}

if ($Disable) {
    $today = $now.ToString('dd/MM/yyyy')
    foreach ($item in $found) {
        $target = "$($item.Tipo) $($item.Login)"
        if (-not $PSCmdlet.ShouldProcess($target, 'Desabilitar por inatividade' + $(if ($MoveToOU) { " e mover para $MoveToOU" } else { '' }))) {
            $item.Acao = 'Simulado'
            continue
        }
        try {
            Disable-ADAccount -Identity $item.DistinguishedName -Confirm:$false
            $note = ("Desabilitado por inatividade em $today ($(if ($null -ne $item.DiasInativo) { "$($item.DiasInativo) dias" } else { 'nunca logou' })). " + $item.Descricao).Trim()
            if ($note.Length -gt 1024) { $note = $note.Substring(0, 1024) }
            Set-ADObject -Identity $item.DistinguishedName -Replace @{ description = $note } -Confirm:$false
            if ($MoveToOU) { Move-ADObject -Identity $item.DistinguishedName -TargetPath $MoveToOU -Confirm:$false }
            $item.Acao = if ($MoveToOU) { 'Desabilitado e movido' } else { 'Desabilitado' }
        }
        catch {
            $item.Acao = "ERRO: $($_.Exception.Message)"
        }
    }
}

$OutputFolder = (New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false).FullName
$csvPath = Join-Path $OutputFolder ("ad-inativos-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmm'))
$found | Sort-Object Tipo, @{ e = { if ($null -eq $_.DiasInativo) { [int]::MaxValue } else { $_.DiasInativo } }; Descending = $true } |
    Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false

$users = @($found | Where-Object Tipo -eq 'Usuário').Count
$pcs   = @($found | Where-Object Tipo -eq 'Computador').Count
Write-Host ''
Write-Host "Inativos há +$InactiveDays dias: $users usuário(s), $pcs computador(es)"
Write-Host "CSV: $csvPath"

$found
