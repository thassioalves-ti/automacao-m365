# Automação PowerShell para Microsoft 365, Intune e Active Directory

Scripts prontos para tarefas que pequenas e médias empresas repetem toda semana: admissão,
desligamento, auditoria de licenças, inventário, segurança de contas, Autopilot e limpeza do AD.

Todos seguem os mesmos princípios:

- **Seguros por padrão**: relatórios são somente leitura; scripts que alteram algo aceitam `-WhatIf` e pedem confirmação.
- **Validam antes de agir**: o onboarding não cria usuário pela metade; o offboarding mostra o plano antes de executar.
- **Deixam rastro**: log em CSV/JSON de tudo o que foi feito, sem gravar senhas em disco.
- **Menor privilégio**: cada script documenta as permissões Graph e a função mínima necessária.

| Script | O que resolve | Altera o ambiente? |
|---|---|---|
| [Invoke-M365Onboarding.ps1](scripts/Invoke-M365Onboarding.ps1) | Cria usuários em lote a partir de CSV: conta, licença, grupos, gestor | Sim (`-WhatIf` valida o CSV) |
| [Invoke-M365Offboarding.ps1](scripts/Invoke-M365Offboarding.ps1) | Desligamento: bloqueia, revoga sessões, caixa compartilhada, remove grupos e licenças | Sim (`-WhatIf` mostra o plano) |
| [Get-M365LicenseAudit.ps1](scripts/Get-M365LicenseAudit.ps1) | Licenças sobrando, contas desabilitadas licenciadas, inativos, desperdício em R$ | Não |
| [Get-IntuneDeviceReport.ps1](scripts/Get-IntuneDeviceReport.ps1) | Conformidade, dispositivos parados, PCs sem BitLocker/FileVault | Não |
| [Get-IntuneInventory.ps1](scripts/Get-IntuneInventory.ps1) | Inventário de hardware e software; Windows 10, disco cheio, apps de acesso remoto não autorizados | Não |
| [Get-EntraMfaReport.ps1](scripts/Get-EntraMfaReport.ps1) | Admins e usuários sem MFA, MFA só por SMS, convidados esquecidos, Padrões de Segurança e Acesso Condicional | Não |
| [Get-AutopilotReport.ps1](scripts/Get-AutopilotReport.ps1) | Autopilot sem perfil, nunca matriculados, PCs da empresa sem registro | Não |
| [Import-AutopilotDevice.ps1](scripts/Import-AutopilotDevice.ps1) | Importa hashes em lote com Group Tag, acompanha o resultado e sincroniza | Sim (`-WhatIf` lista o que seria importado) |
| [Find-ADInactiveAccount.ps1](scripts/Find-ADInactiveAccount.ps1) | Usuários e computadores inativos no AD local; desabilita e move para quarentena | Só com `-Disable` |

## Demonstração sem tenant

Todos os relatórios têm modo demonstração com dados fictícios:

```powershell
.\scripts\Get-M365LicenseAudit.ps1 -Demo
.\scripts\Get-IntuneDeviceReport.ps1 -Demo
.\scripts\Get-IntuneInventory.ps1 -Demo
.\scripts\Get-EntraMfaReport.ps1 -Demo
.\scripts\Get-AutopilotReport.ps1 -Demo
```

Os arquivos saem em `.\relatorios` (CSV com `;` para abrir direto no Excel em português, e HTML).

## Requisitos

- Windows PowerShell 5.1 ou PowerShell 7+
- `Install-Module Microsoft.Graph -Scope CurrentUser`
- Para opções de e-mail do offboarding: `Install-Module ExchangeOnlineManagement -Scope CurrentUser`
- Para o script de AD: RSAT (módulo ActiveDirectory)

## Exemplos

```powershell
# Validar um lote de admissões sem criar nada
Import-Csv .\exemplos\novos-usuarios.exemplo.csv -Delimiter ';' | .\scripts\Invoke-M365Onboarding.ps1 -WhatIf

# Ver o plano de desligamento
.\scripts\Invoke-M365Offboarding.ps1 -UserPrincipalName joao.pires@contoso.com.br -ConvertToShared -WhatIf

# Auditoria de licenças com preços reais do cliente
.\scripts\Get-M365LicenseAudit.ps1 -InactiveDays 45 -PriceTablePath .\exemplos\precos-licencas.exemplo.csv

# Relatório de inativos no AD (não altera nada)
.\scripts\Find-ADInactiveAccount.ps1 -InactiveDays 120

# Importar hashes do Autopilot coletados com Get-WindowsAutopilotInfo
.\scripts\Import-AutopilotDevice.ps1 -Path C:\Temp\hashes -GroupTag FILIAL-SP -WhatIf
```

## Observação sobre codificação

Os scripts estão salvos em UTF-8 **com BOM** para que os acentos funcionem no Windows PowerShell 5.1.
Se editar e salvar sem BOM, as mensagens com acento aparecem corrompidas no 5.1.

## Licença

MIT. Use, adapte e cite.
