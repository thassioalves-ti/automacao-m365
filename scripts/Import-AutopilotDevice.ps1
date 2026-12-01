<#
.SYNOPSIS
    Importa hashes de hardware para o Windows Autopilot a partir de CSV, acompanha o resultado
    e sincroniza o serviço.

.DESCRIPTION
    Lê um ou mais CSVs no formato gerado pelo Get-WindowsAutopilotInfo
    (colunas "Device Serial Number", "Windows Product ID", "Hardware Hash" e, opcionalmente,
    "Group Tag" e "Assigned User") e:
      1. ignora séries que já estão registradas no Autopilot deste tenant
      2. importa os demais, aplicando -GroupTag quando o CSV não trouxer um
      3. acompanha cada importação até concluir ou falhar, traduzindo os erros mais comuns
      4. remove os registros temporários de importação e dispara a sincronização do Autopilot
    Use -WhatIf para ver o que seria importado sem enviar nada.

    Como coletar o hash em cada computador (PowerShell como administrador):
        Install-Script -Name Get-WindowsAutopilotInfo -Scope CurrentUser
        Get-WindowsAutopilotInfo -OutputFile C:\Temp\hash-$env:COMPUTERNAME.csv

.PARAMETER Path
    Arquivo(s) CSV ou pasta com CSVs.
.PARAMETER GroupTag
    Group Tag aplicada quando a linha do CSV não tiver uma.
.PARAMETER TimeoutMinutes
    Tempo máximo esperando o processamento das importações. Padrão: 15.
.PARAMETER LogFolder
    Pasta do log. Padrão: .\logs

.EXAMPLE
    .\Import-AutopilotDevice.ps1 -Path C:\Temp\hashes -GroupTag FILIAL-SP -WhatIf

.EXAMPLE
    .\Import-AutopilotDevice.ps1 -Path .\hash-NB-031.csv, .\hash-NB-032.csv -GroupTag MATRIZ

.NOTES
    Requer o módulo Microsoft.Graph:  Install-Module Microsoft.Graph -Scope CurrentUser
    Permissão Graph: DeviceManagementServiceConfig.ReadWrite.All
    Função mínima sugerida: Intune Administrator (ou função personalizada com permissão de Autopilot).
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string[]]$Path,

    [string]$GroupTag,

    [ValidateRange(1, 60)]
    [int]$TimeoutMinutes = 15,

    [string]$LogFolder = (Join-Path -Path (Get-Location) -ChildPath 'logs')
)

$ErrorActionPreference = 'Stop'

# Erros comuns de importação (deviceErrorCode) traduzidos.
$knownErrors = @{
    806 = 'Este equipamento já está registrado neste tenant.'
    808 = 'Este equipamento está registrado em OUTRO tenant. Peça ao dono anterior (ou ao revendedor) para remover o registro.'
}

#region Leitura dos CSVs
$files = foreach ($p in $Path) {
    $item = Get-Item -LiteralPath $p
    if ($item.PSIsContainer) { Get-ChildItem -LiteralPath $item.FullName -Filter *.csv -File } else { $item }
}
$entries = foreach ($f in $files) {
    foreach ($line in (Import-Csv -LiteralPath $f.FullName)) {
        $serial = [string]$line.'Device Serial Number'
        $hash   = [string]$line.'Hardware Hash'
        if (-not $serial -or -not $hash) {
            Write-Warning "$($f.Name): linha sem série ou hash, ignorada."
            continue
        }
        $tag = if ($line.PSObject.Properties['Group Tag'] -and $line.'Group Tag') { $line.'Group Tag' } else { $GroupTag }
        [pscustomobject]@{
            Arquivo  = $f.Name
            Serie    = $serial.Trim()
            Produto  = [string]$line.'Windows Product ID'
            Hash     = $hash.Trim()
            GroupTag = $tag
            Usuario  = if ($line.PSObject.Properties['Assigned User']) { [string]$line.'Assigned User' } else { '' }
        }
    }
}
$entries = @($entries | Sort-Object Serie -Unique)
if ($entries.Count -eq 0) { throw 'Nenhuma linha válida encontrada nos CSVs informados.' }
Write-Host "$($entries.Count) equipamento(s) lido(s) de $(@($files).Count) arquivo(s)."
#endregion

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    throw 'Módulo Microsoft.Graph não encontrado. Instale com: Install-Module Microsoft.Graph -Scope CurrentUser'
}
Import-Module Microsoft.Graph.Authentication
Connect-MgGraph -Scopes 'DeviceManagementServiceConfig.ReadWrite.All' -NoWelcome

$base = 'https://graph.microsoft.com/v1.0/deviceManagement'

function Get-AllPages([string]$Uri) {
    $out = New-Object System.Collections.Generic.List[object]
    while ($Uri) {
        $page = Invoke-MgGraphRequest -Method GET -Uri $Uri
        foreach ($v in $page.value) { $out.Add($v) }
        $Uri = $page.'@odata.nextLink'
    }
    $out
}

# ---------- 1. Já registrados ----------
$existing = @{}
Get-AllPages "$base/windowsAutopilotDeviceIdentities?`$select=serialNumber" |
    ForEach-Object { if ($_.serialNumber) { $existing[$_.serialNumber.ToUpper()] = $true } }

$results = New-Object System.Collections.Generic.List[object]
$toImport = foreach ($e in $entries) {
    if ($existing[$e.Serie.ToUpper()]) {
        $results.Add([pscustomobject]@{ Serie = $e.Serie; GroupTag = $e.GroupTag; Resultado = 'Já registrado (ignorado)'; Detalhe = '' })
        continue
    }
    $e
}
$toImport = @($toImport)
Write-Host "$($toImport.Count) para importar, $($entries.Count - $toImport.Count) já registrado(s)."

# ---------- 2. Importação ----------
$pending = @{}
foreach ($e in $toImport) {
    $label = if ($e.GroupTag) { "Importar no Autopilot com Group Tag '$($e.GroupTag)'" } else { 'Importar no Autopilot sem Group Tag' }
    if (-not $PSCmdlet.ShouldProcess($e.Serie, $label)) {
        $results.Add([pscustomobject]@{ Serie = $e.Serie; GroupTag = $e.GroupTag; Resultado = 'Simulado'; Detalhe = $e.Arquivo })
        continue
    }
    $body = @{
        '@odata.type'      = '#microsoft.graph.importedWindowsAutopilotDeviceIdentity'
        serialNumber       = $e.Serie
        productKey         = $e.Produto
        hardwareIdentifier = $e.Hash          # o CSV já traz o hash em Base64
        groupTag           = [string]$e.GroupTag
        state              = @{ deviceImportStatus = 'pending'; deviceRegistrationId = ''; deviceErrorCode = 0; deviceErrorName = '' }
    }
    if ($e.Usuario) { $body.assignedUserPrincipalName = $e.Usuario }
    try {
        $created = Invoke-MgGraphRequest -Method POST -Uri "$base/importedWindowsAutopilotDeviceIdentities" `
            -Body ($body | ConvertTo-Json -Depth 4) -ContentType 'application/json'
        $pending[$created.id] = $e
        Write-Host "  enviado: $($e.Serie)"
    }
    catch {
        $results.Add([pscustomobject]@{ Serie = $e.Serie; GroupTag = $e.GroupTag; Resultado = 'Erro no envio'; Detalhe = $_.Exception.Message })
    }
}

# ---------- 3. Acompanhamento ----------
if ($pending.Count -gt 0) {
    Write-Host "Aguardando o processamento de $($pending.Count) importação(ões)..."
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    while ($pending.Count -gt 0 -and (Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 30
        foreach ($id in @($pending.Keys)) {
            $item = Invoke-MgGraphRequest -Method GET -Uri "$base/importedWindowsAutopilotDeviceIdentities/$id"
            $status = [string]$item.state.deviceImportStatus
            if ($status -notin 'complete', 'error') { continue }
            $e = $pending[$id]
            $code = [int]$item.state.deviceErrorCode
            $detail = if ($status -eq 'error') {
                if ($knownErrors.ContainsKey($code)) { "$code - $($knownErrors[$code])" } else { "$code - $($item.state.deviceErrorName)" }
            } else { '' }
            $results.Add([pscustomobject]@{
                Serie = $e.Serie; GroupTag = $e.GroupTag
                Resultado = if ($status -eq 'complete') { 'Importado' } else { 'Falhou' }
                Detalhe = $detail
            })
            Write-Host ("  {0}: {1} {2}" -f $e.Serie, $status, $detail)
            # Remove o registro temporário de importação (o dispositivo continua no Autopilot).
            try { Invoke-MgGraphRequest -Method DELETE -Uri "$base/importedWindowsAutopilotDeviceIdentities/$id" | Out-Null } catch { }
            $pending.Remove($id)
        }
    }
    foreach ($id in @($pending.Keys)) {
        $e = $pending[$id]
        $results.Add([pscustomobject]@{ Serie = $e.Serie; GroupTag = $e.GroupTag; Resultado = 'Ainda processando'; Detalhe = 'Confira no portal do Intune em alguns minutos.' })
    }

    # ---------- 4. Sincronização ----------
    if (@($results | Where-Object Resultado -eq 'Importado').Count -gt 0) {
        try {
            Invoke-MgGraphRequest -Method POST -Uri "$base/windowsAutopilotSettings/sync" | Out-Null
            Write-Host 'Sincronização do Autopilot solicitada. A atribuição de perfil pode levar de 15 a 30 minutos.'
        }
        catch { Write-Warning "Não foi possível disparar a sincronização (o serviço limita a uma a cada 10 minutos): $($_.Exception.Message)" }
    }
}

$folder = (New-Item -ItemType Directory -Path $LogFolder -Force -WhatIf:$false).FullName
$log = Join-Path $folder ("autopilot-import-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
$results | Export-Csv -Path $log -NoTypeInformation -Encoding UTF8 -Delimiter ';' -WhatIf:$false

Write-Host ''
$results | Group-Object Resultado | ForEach-Object { Write-Host ('{0,-26} {1}' -f $_.Name, $_.Count) }
Write-Host "Log: $log"

$results
