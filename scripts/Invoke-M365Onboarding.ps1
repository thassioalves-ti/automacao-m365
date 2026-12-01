<#
.SYNOPSIS
    Cria usuários no Microsoft 365 / Entra ID a partir de um CSV: conta, licença, grupos e gestor.

.DESCRIPTION
    Para cada linha do CSV (ou objeto recebido pelo pipeline):
      1. valida tudo antes de criar: e-mail livre, licença existente e com saldo, grupos e gestor existentes
      2. cria a conta com senha temporária forte (troca obrigatória no primeiro login)
      3. atribui as licenças
      4. adiciona aos grupos
      5. define o gestor
    Se a validação falhar, o usuário não é criado (nada fica pela metade).
    Use -WhatIf para só validar o CSV, sem criar nada.

    Gera um log CSV SEM as senhas. As senhas temporárias saem apenas no pipeline:
    entregue-as por canal seguro (ex.: pessoalmente ou link de uso único), nunca por e-mail aberto.

.PARAMETER GivenName
    Nome.
.PARAMETER Surname
    Sobrenome.
.PARAMETER UserPrincipalName
    E-mail/login do novo usuário.
.PARAMETER Department
    Departamento (opcional).
.PARAMETER JobTitle
    Cargo (opcional).
.PARAMETER ManagerUpn
    E-mail do gestor (opcional).
.PARAMETER Groups
    Nomes dos grupos separados por | (ex.: "Financeiro|Todos os Colaboradores").
.PARAMETER Licenses
    SkuPartNumber das licenças separados por | (ex.: SPB = Microsoft 365 Business Premium).
    Liste os do tenant com: Get-MgSubscribedSku | Select SkuPartNumber, ConsumedUnits
.PARAMETER UsageLocation
    País de uso, obrigatório para licenciar. Padrão: BR.
.PARAMETER LogFolder
    Pasta do log. Padrão: .\logs

.EXAMPLE
    Import-Csv .\novos-usuarios.csv -Delimiter ';' | .\Invoke-M365Onboarding.ps1 -WhatIf
    Valida o CSV inteiro sem criar nada.

.EXAMPLE
    $novos = Import-Csv .\novos-usuarios.csv -Delimiter ';' | .\Invoke-M365Onboarding.ps1
    $novos | Format-Table UPN, Status, SenhaTemporaria

.NOTES
    Requer o módulo Microsoft.Graph:  Install-Module Microsoft.Graph -Scope CurrentUser
    Permissões Graph: User.ReadWrite.All, Group.ReadWrite.All, Organization.Read.All, LicenseAssignment.ReadWrite.All
    Função mínima sugerida para quem executa: User Administrator (+ Groups Administrator se houver grupos de segurança).
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
    [string]$GivenName,

    [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
    [string]$Surname,

    [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
    [Alias('UPN', 'Email')]
    [string]$UserPrincipalName,

    [Parameter(ValueFromPipelineByPropertyName)]
    [string]$Department,

    [Parameter(ValueFromPipelineByPropertyName)]
    [string]$JobTitle,

    [Parameter(ValueFromPipelineByPropertyName)]
    [string]$ManagerUpn,

    [Parameter(ValueFromPipelineByPropertyName)]
    [string[]]$Groups,

    [Parameter(ValueFromPipelineByPropertyName)]
    [string[]]$Licenses,

    [ValidatePattern('^[A-Z]{2}$')]
    [string]$UsageLocation = 'BR',

    [string]$LogFolder = (Join-Path -Path (Get-Location) -ChildPath 'logs')
)

begin {
    $ErrorActionPreference = 'Stop'

    function New-TempPassword {
        param([int]$Length = 16)
        $sets = 'ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnpqrstuvwxyz', '23456789', '!@#$%*?-_'
        $all  = -join $sets
        $rng  = [System.Security.Cryptography.RandomNumberGenerator]::Create()
        $buf  = New-Object byte[] 4
        $next = { param([int]$max) $rng.GetBytes($buf); [BitConverter]::ToUInt32($buf, 0) % $max }
        # Garante ao menos um caractere de cada grupo e completa com caracteres aleatórios.
        $chars = @(foreach ($s in $sets) { $s[(& $next $s.Length)] })
        for ($i = $chars.Count; $i -lt $Length; $i++) { $chars += $all[(& $next $all.Length)] }
        -join ($chars | Sort-Object { & $next 1000000 })
    }

    function Invoke-WithRetry {
        # Logo após criar a conta o Entra ID pode levar alguns segundos para replicar.
        param([scriptblock]$Action, [int]$Attempts = 4, [int]$DelaySeconds = 5)
        for ($i = 1; ; $i++) {
            try { return (& $Action) }
            catch {
                if ($i -ge $Attempts) { throw }
                Start-Sleep -Seconds ($DelaySeconds * $i)
            }
        }
    }

    function Split-List([string[]]$Value) {
        @($Value | ForEach-Object { $_ -split '\|' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }

    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
        throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Users.Actions,
                  Microsoft.Graph.Groups, Microsoft.Graph.Identity.DirectoryManagement
    Connect-MgGraph -Scopes 'User.ReadWrite.All', 'Group.ReadWrite.All', 'Organization.Read.All', 'LicenseAssignment.ReadWrite.All' -NoWelcome

    $skuIndex = @{}
    Get-MgSubscribedSku -All | ForEach-Object { $skuIndex[$_.SkuPartNumber] = $_ }
    $reserved   = @{}   # licenças já usadas neste lote, para não contar saldo duas vezes
    $groupCache = @{}
    $log        = New-Object System.Collections.Generic.List[object]
}

process {
    $upn         = $UserPrincipalName.Trim().ToLower()
    $displayName = ('{0} {1}' -f $GivenName.Trim(), $Surname.Trim()).Trim()
    $groupList   = Split-List $Groups
    $licenseList = Split-List $Licenses
    $notes       = New-Object System.Collections.Generic.List[string]
    $status      = 'Pendente'
    $password    = $null

    try {
        # ---------- 1. Validação ----------
        if ($upn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw "E-mail inválido: $upn" }
        $safeUpn = $upn.Replace("'", "''")
        if (Get-MgUser -Filter "userPrincipalName eq '$safeUpn'") { throw "Já existe um usuário com o e-mail $upn" }

        $skuIds = foreach ($l in $licenseList) {
            $sku = $skuIndex[$l]
            if (-not $sku) { throw "Licença '$l' não existe neste tenant (use o SkuPartNumber, ex.: SPB)" }
            $free = $sku.PrepaidUnits.Enabled - $sku.ConsumedUnits - [int]$reserved[$l]
            if ($free -le 0) { throw "Sem licenças livres de '$l'" }
            $sku.SkuId
        }

        $groupIds = foreach ($g in $groupList) {
            if (-not $groupCache.ContainsKey($g)) {
                $found = @(Get-MgGroup -Filter "displayName eq '$($g.Replace("'", "''"))'" -All)
                if ($found.Count -ne 1) { throw "Grupo '$g': $($found.Count) encontrado(s), esperado exatamente 1" }
                if ($found[0].GroupTypes -contains 'DynamicMembership') { throw "Grupo '$g' é dinâmico; a associação é automática" }
                $groupCache[$g] = $found[0].Id
            }
            $groupCache[$g]
        }

        $manager = $null
        if ($ManagerUpn) {
            try { $manager = Get-MgUser -UserId $ManagerUpn.Trim() }
            catch { throw "Gestor não encontrado: $ManagerUpn" }
        }

        if (-not $PSCmdlet.ShouldProcess($upn, "Criar usuário '$displayName' com $(@($skuIds).Count) licença(s) e $(@($groupIds).Count) grupo(s)")) {
            $status = 'Validado (simulação)'
            return
        }

        # ---------- 2. Criação da conta ----------
        $password = New-TempPassword
        $nick = ($upn.Split('@')[0] -replace '[^a-z0-9._-]', '')
        $body = @{
            accountEnabled    = $true
            displayName       = $displayName
            givenName         = $GivenName.Trim()
            surname           = $Surname.Trim()
            userPrincipalName = $upn
            mailNickname      = $nick
            usageLocation     = $UsageLocation
            passwordProfile   = @{ password = $password; forceChangePasswordNextSignIn = $true }
        }
        if ($Department) { $body.department = $Department.Trim() }
        if ($JobTitle)   { $body.jobTitle   = $JobTitle.Trim() }
        $newUser = New-MgUser -BodyParameter $body
        $status = 'Criado'
        $notes.Add('conta criada')

        # ---------- 3-5. Licenças, grupos e gestor (falhas viram aviso, a conta já existe) ----------
        if ($skuIds) {
            try {
                $add = @($skuIds | ForEach-Object { @{ SkuId = $_ } })
                Invoke-WithRetry { Set-MgUserLicense -UserId $newUser.Id -AddLicenses $add -RemoveLicenses @() | Out-Null }
                foreach ($l in $licenseList) { $reserved[$l] = [int]$reserved[$l] + 1 }
                $notes.Add("licenças: $($licenseList -join ', ')")
            }
            catch { $status = 'Criado com avisos'; $notes.Add("ERRO licença: $($_.Exception.Message)") }
        }

        for ($i = 0; $i -lt @($groupIds).Count; $i++) {
            $gid = @($groupIds)[$i]; $gname = $groupList[$i]
            try {
                Invoke-WithRetry { New-MgGroupMember -GroupId $gid -DirectoryObjectId $newUser.Id }
                $notes.Add("grupo: $gname")
            }
            catch { $status = 'Criado com avisos'; $notes.Add("ERRO grupo '$gname': $($_.Exception.Message)") }
        }

        if ($manager) {
            try {
                $ref = @{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$($manager.Id)" }
                Invoke-WithRetry { Set-MgUserManagerByRef -UserId $newUser.Id -BodyParameter $ref }
                $notes.Add("gestor: $($manager.UserPrincipalName)")
            }
            catch { $status = 'Criado com avisos'; $notes.Add("ERRO gestor: $($_.Exception.Message)") }
        }
    }
    catch {
        $status = 'Falhou'
        $notes.Add($_.Exception.Message)
    }
    finally {
        $entry = [pscustomobject]@{
            Data     = Get-Date -Format 'dd/MM/yyyy HH:mm:ss'
            UPN      = $upn
            Nome     = $displayName
            Status   = $status
            Detalhes = $notes -join ' | '
        }
        $log.Add($entry)
        $color = switch -Wildcard ($status) { 'Falhou' { 'Red' } '*avisos' { 'Yellow' } default { 'Green' } }
        Write-Host ('[{0}] {1} - {2}' -f $status, $upn, $entry.Detalhes) -ForegroundColor $color

        # Única saída com a senha: o pipeline. Ela não vai para o log em disco.
        [pscustomobject]@{
            UPN             = $entry.UPN
            Nome            = $entry.Nome
            Status          = $entry.Status
            SenhaTemporaria = $password
            Detalhes        = $entry.Detalhes
        }
    }
}

end {
    if ($log.Count -gt 0) {
        $folder = (New-Item -ItemType Directory -Path $LogFolder -Force -WhatIf:$false).FullName
        $path = Join-Path $folder ("onboarding-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
        $log | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false
        Write-Host "Log (sem senhas): $path"
    }
}
