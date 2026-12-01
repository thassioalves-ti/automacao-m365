<#
.SYNOPSIS
    Desligamento de colaborador no Microsoft 365: bloqueia acesso, trata a caixa de e-mail,
    remove grupos e licenças, e guarda um "antes" em JSON para conferência ou reversão.

.DESCRIPTION
    Ordem das ações (a ordem importa):
      1. Fotografa o estado atual (grupos, licenças, gestor, dispositivos) em JSON
      2. Desabilita a conta e troca a senha por uma aleatória
      3. Revoga as sessões ativas (desloga de todos os apps e dispositivos)
      4. [Exchange] converte a caixa em compartilhada, encaminha, resposta automática, oculta da GAL
         Feito ANTES de tirar a licença: caixa de usuário sem licença é apagada após 30 dias,
         caixa compartilhada (até 50 GB, sem arquivo morto) não precisa de licença.
      5. Remove dos grupos (exceto dinâmicos e sincronizados do AD local, que vão para pendências)
      6. Remove as licenças atribuídas diretamente (as herdadas de grupo saem no passo 5)

    Mostra o plano e pede UMA confirmação por usuário. Use -WhatIf para ver o plano sem executar.

    Usuário sincronizado do AD local: desabilitar e trocar senha deve ser feito no AD
    (Disable-ADAccount); o script pula esses passos e registra como pendência.

.PARAMETER UserPrincipalName
    E-mail do colaborador desligado.
.PARAMETER ConvertToShared
    Converte a caixa em compartilhada (para o gestor continuar acessando os e-mails).
.PARAMETER ForwardTo
    Encaminha novos e-mails para este destinatário interno (mantém cópia na caixa).
.PARAMETER AutoReplyMessage
    Ativa resposta automática interna e externa com este texto.
.PARAMETER HideFromGal
    Oculta a caixa do catálogo de endereços.
.PARAMETER KeepGroups
    Não remove dos grupos.
.PARAMETER KeepLicenses
    Não remove licenças.
.PARAMETER ReportFolder
    Pasta dos relatórios JSON. Padrão: .\offboarding

.EXAMPLE
    .\Invoke-M365Offboarding.ps1 -UserPrincipalName joao.pires@contoso.com.br -WhatIf

.EXAMPLE
    .\Invoke-M365Offboarding.ps1 -UserPrincipalName joao.pires@contoso.com.br -ConvertToShared `
        -AutoReplyMessage 'João não faz mais parte da equipe. Fale com financeiro@contoso.com.br.' -HideFromGal

.NOTES
    Requer: Microsoft.Graph e, para opções de e-mail, ExchangeOnlineManagement.
    Permissões Graph: User.ReadWrite.All, Group.ReadWrite.All, User.RevokeSessions.All,
                      User-PasswordProfile.ReadWrite.All, LicenseAssignment.ReadWrite.All,
                      DeviceManagementManagedDevices.Read.All
    Os dispositivos do usuário são só listados. Wipe/retire fica a critério do cliente.
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
    [Alias('UPN', 'Email')]
    [string]$UserPrincipalName,

    [switch]$ConvertToShared,
    [string]$ForwardTo,
    [string]$AutoReplyMessage,
    [switch]$HideFromGal,
    [switch]$KeepGroups,
    [switch]$KeepLicenses,

    [string]$ReportFolder = (Join-Path -Path (Get-Location) -ChildPath 'offboarding')
)

begin {
    $ErrorActionPreference = 'Stop'

    function New-RandomPassword {
        $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
        $buf = New-Object byte[] 24
        $rng.GetBytes($buf)
        # Base64 de 24 bytes + sufixo garante maiúscula, minúscula, número e símbolo.
        [Convert]::ToBase64String($buf) + 'aZ9!'
    }

    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
        throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Users.Actions,
                  Microsoft.Graph.Groups, Microsoft.Graph.Identity.DirectoryManagement
    Connect-MgGraph -NoWelcome -Scopes 'User.ReadWrite.All', 'Group.ReadWrite.All', 'User.RevokeSessions.All',
        'User-PasswordProfile.ReadWrite.All', 'LicenseAssignment.ReadWrite.All', 'DeviceManagementManagedDevices.Read.All'

    $useExchange = $ConvertToShared -or $ForwardTo -or $AutoReplyMessage -or $HideFromGal
    if ($useExchange) {
        if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
            throw 'Opções de e-mail exigem o módulo ExchangeOnlineManagement: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
        }
        Import-Module ExchangeOnlineManagement
        Connect-ExchangeOnline -ShowBanner:$false
    }

    $skuName = @{}
    Get-MgSubscribedSku -All | ForEach-Object { $skuName[[string]$_.SkuId] = $_.SkuPartNumber }

    $ReportFolder = (New-Item -ItemType Directory -Path $ReportFolder -Force -WhatIf:$false).FullName
}

process {
    $upn = $UserPrincipalName.Trim().ToLower()
    Write-Host ''
    Write-Host "=== Offboarding: $upn ===" -ForegroundColor Cyan

    try {
        $user = Get-MgUser -UserId $upn -Property 'id', 'displayName', 'userPrincipalName', 'accountEnabled',
                                                  'onPremisesSyncEnabled', 'licenseAssignmentStates'
    }
    catch {
        Write-Warning "Usuário não encontrado: $upn"
        return
    }

    # ---------- 1. Foto do estado atual ----------
    $memberOf = @(Get-MgUserMemberOf -UserId $user.Id -All)
    $groups = foreach ($m in $memberOf) {
        $p = $m.AdditionalProperties
        if ($p['@odata.type'] -ne '#microsoft.graph.group') { continue }
        $types = @($p['groupTypes'])
        [pscustomobject]@{
            Id           = $m.Id
            Nome         = $p['displayName']
            Email        = $p['mail']
            Dinamico     = $types -contains 'DynamicMembership'
            M365         = $types -contains 'Unified'
            EmailHab     = [bool]$p['mailEnabled']
            Sincronizado = [bool]$p['onPremisesSyncEnabled']
        }
    }
    $groups = @($groups)
    $roles = @($memberOf | Where-Object { $_.AdditionalProperties['@odata.type'] -eq '#microsoft.graph.directoryRole' } |
               ForEach-Object { $_.AdditionalProperties['displayName'] })

    $licStates  = @($user.LicenseAssignmentStates)
    $directSkus = @($licStates | Where-Object { -not $_.AssignedByGroup } | ForEach-Object { [string]$_.SkuId } | Select-Object -Unique)
    $groupSkus  = @($licStates | Where-Object { $_.AssignedByGroup } | ForEach-Object { [string]$_.SkuId } | Select-Object -Unique)
    $nameOf     = { param($id) if ($skuName[$id]) { $skuName[$id] } else { $id } }

    $manager = $null
    try { $manager = (Get-MgUserManager -UserId $user.Id).AdditionalProperties['userPrincipalName'] } catch { }

    $devices = @()
    try {
        $devices = @(Get-MgUserManagedDevice -UserId $user.Id -All | ForEach-Object {
            [pscustomobject]@{ Nome = $_.DeviceName; Sistema = $_.OperatingSystem; Serie = $_.SerialNumber; Id = $_.Id }
        })
    }
    catch { Write-Warning "Não foi possível listar dispositivos: $($_.Exception.Message)" }

    $before = [ordered]@{
        Usuario             = $user.UserPrincipalName
        Nome                = $user.DisplayName
        ContaHabilitada     = $user.AccountEnabled
        SincronizadoDoAD    = [bool]$user.OnPremisesSyncEnabled
        Gestor              = $manager
        Grupos              = $groups
        FuncoesAdmin        = $roles
        LicencasDiretas     = @($directSkus | ForEach-Object { & $nameOf $_ })
        LicencasPorGrupo    = @($groupSkus  | ForEach-Object { & $nameOf $_ })
        Dispositivos        = $devices
    }

    # ---------- Montagem do plano ----------
    $plan    = New-Object System.Collections.Generic.List[object]
    $pending = New-Object System.Collections.Generic.List[string]
    $synced  = [bool]$user.OnPremisesSyncEnabled

    if ($synced) {
        $pending.Add('Conta sincronizada do AD local: desabilite e troque a senha no AD (ex.: Disable-ADAccount) e aguarde a sincronização.')
    }
    else {
        $plan.Add([pscustomobject]@{ Tipo = 'Desabilitar';  Desc = 'Desabilitar a conta' })
        $plan.Add([pscustomobject]@{ Tipo = 'ResetarSenha'; Desc = 'Trocar a senha por uma aleatória' })
    }
    $plan.Add([pscustomobject]@{ Tipo = 'RevogarSessoes'; Desc = 'Revogar todas as sessões ativas' })

    if ($ConvertToShared)  { $plan.Add([pscustomobject]@{ Tipo = 'Compartilhada'; Desc = 'Converter a caixa em compartilhada' }) }
    if ($ForwardTo)        { $plan.Add([pscustomobject]@{ Tipo = 'Encaminhar';    Desc = "Encaminhar e-mails para $ForwardTo" }) }
    if ($AutoReplyMessage) { $plan.Add([pscustomobject]@{ Tipo = 'RespostaAuto';  Desc = 'Ativar resposta automática' }) }
    if ($HideFromGal)      { $plan.Add([pscustomobject]@{ Tipo = 'OcultarGal';    Desc = 'Ocultar do catálogo de endereços' }) }

    if (-not $KeepGroups) {
        foreach ($g in $groups) {
            if ($g.Dinamico) { $pending.Add("Grupo dinâmico '$($g.Nome)': sai sozinho quando os atributos mudarem."); continue }
            if ($g.Sincronizado) { $pending.Add("Grupo '$($g.Nome)' vem do AD local: remova no AD."); continue }
            if ($g.EmailHab -and -not $g.M365) {
                # Lista de distribuição ou grupo de segurança habilitado para e-mail: só via Exchange.
                if ($useExchange) { $plan.Add([pscustomobject]@{ Tipo = 'RemoverLista'; Desc = "Remover da lista '$($g.Nome)'"; Id = $g.Email }) }
                else { $pending.Add("Lista '$($g.Nome)': remova pelo Exchange (rode com uma opção de e-mail para automatizar).") }
                continue
            }
            $plan.Add([pscustomobject]@{ Tipo = 'RemoverGrupo'; Desc = "Remover do grupo '$($g.Nome)'"; Id = $g.Id })
        }
    }
    if (-not $KeepLicenses -and $directSkus.Count -gt 0) {
        $names = ($directSkus | ForEach-Object { & $nameOf $_ }) -join ', '
        $plan.Add([pscustomobject]@{ Tipo = 'RemoverLicencas'; Desc = "Remover licenças diretas: $names"; Ids = $directSkus })
    }
    foreach ($r in $roles) { $pending.Add("Usuário tem função administrativa '$r': revise e remova.") }
    if ($devices.Count -gt 0) { $pending.Add("$($devices.Count) dispositivo(s) no Intune: decida entre recolher o equipamento, retire ou wipe.") }

    Write-Host 'Plano:'
    $plan    | ForEach-Object { Write-Host "  - $($_.Desc)" }
    $pending | ForEach-Object { Write-Host "  ! $_" -ForegroundColor Yellow }

    $stamp      = Get-Date -Format 'yyyyMMdd-HHmmss'
    $reportPath = Join-Path $ReportFolder ('offboarding-{0}-{1}.json' -f ($upn -replace '[^a-z0-9._-]', '_'), $stamp)
    $results    = New-Object System.Collections.Generic.List[object]

    if ($PSCmdlet.ShouldProcess($upn, "Executar offboarding ($($plan.Count) ações)")) {
        # ---------- 2-6. Execução ----------
        foreach ($step in $plan) {
            try {
                switch ($step.Tipo) {
                    'Desabilitar'     { Update-MgUser -UserId $user.Id -AccountEnabled:$false -Confirm:$false }
                    'ResetarSenha'    { Update-MgUser -UserId $user.Id -Confirm:$false -PasswordProfile @{
                                            password = (New-RandomPassword); forceChangePasswordNextSignIn = $true } }
                    'RevogarSessoes'  { Revoke-MgUserSignInSession -UserId $user.Id -Confirm:$false | Out-Null }
                    'Compartilhada'   { Set-Mailbox -Identity $upn -Type Shared -Confirm:$false }
                    'Encaminhar'      { Set-Mailbox -Identity $upn -ForwardingAddress $ForwardTo -DeliverToMailboxAndForward $true -Confirm:$false }
                    'RespostaAuto'    { Set-MailboxAutoReplyConfiguration -Identity $upn -AutoReplyState Enabled -ExternalAudience All `
                                            -InternalMessage $AutoReplyMessage -ExternalMessage $AutoReplyMessage -Confirm:$false }
                    'OcultarGal'      { Set-Mailbox -Identity $upn -HiddenFromAddressListsEnabled $true -Confirm:$false }
                    'RemoverLista'    { Remove-DistributionGroupMember -Identity $step.Id -Member $upn -BypassSecurityGroupManagerCheck -Confirm:$false }
                    'RemoverGrupo'    { Remove-MgGroupMemberByRef -GroupId $step.Id -DirectoryObjectId $user.Id -Confirm:$false }
                    'RemoverLicencas' { Set-MgUserLicense -UserId $user.Id -AddLicenses @() -RemoveLicenses $step.Ids -Confirm:$false | Out-Null }
                }
                $results.Add([pscustomobject]@{ Acao = $step.Desc; Resultado = 'OK' })
                Write-Host "  [OK]   $($step.Desc)" -ForegroundColor Green
            }
            catch {
                $results.Add([pscustomobject]@{ Acao = $step.Desc; Resultado = "ERRO: $($_.Exception.Message)" })
                Write-Host "  [ERRO] $($step.Desc): $($_.Exception.Message)" -ForegroundColor Red
            }
        }
        $mode = 'Executado'
    }
    else {
        $mode = 'Simulado'
    }

    $report = [ordered]@{
        Data       = Get-Date -Format 's'
        Modo       = $mode
        Antes      = $before
        Acoes      = if ($results.Count) { $results } else { @($plan | Select-Object Desc) }
        Pendencias = $pending
    }
    [System.IO.File]::WriteAllText($reportPath, ($report | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding $false))
    Write-Host "Relatório: $reportPath"

    [pscustomobject]@{
        Usuario    = $upn
        Modo       = $mode
        Acoes      = $plan.Count
        Erros      = @($results | Where-Object { $_.Resultado -ne 'OK' }).Count
        Pendencias = $pending.Count
        Relatorio  = $reportPath
    }
}
