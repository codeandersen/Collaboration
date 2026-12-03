---
agent: devin-local
created: 2026-11-27
status: Implementeret (app-only) – klar til test med kundens eksempel
---
# Fjern møder oprettet af en fratrådt medarbejder fra brugernes kalendere

Et PowerShell-script under `Exchange Online\` skal finde møder, som en fratrådt medarbejder har oprettet, og fjerne dem fra brugernes kalendere.

## Beslutninger indtil nu
- Den fratrådte medarbejders postkasse er typisk **slettet**. Derfor kan `Remove-CalendarEvents -CancelOrganizedMeetings` ikke bruges, fordi den kræver, at arrangørens postkasse findes.
- **Kun brugerpostkasser** (`RecipientTypeDetails UserMailbox`). Shared mailboxes, mødelokaler og udstyr er ikke med.
- **Ingen GUI.** Der kan være mange møder, så scriptet laver en CSV, som gennemgås i Excel. Sletningen kører bagefter ud fra CSV-filen.
- **Preview er standard.** Der slettes kun med en eksplicit `-Execute`.
- Metode: **Microsoft Graph**. Om det bliver app-only eller delegated, afventer svar fra kunden (se "Åbne spørgsmål").

## Hvorfor Graph?
EXO har ingen cmdlet, der kan slette kalenderelementer i andres postkasser, når arrangøren er slettet. `Search-Mailbox` er udfaset, og EWS/ApplicationImpersonation er lukket ned. Alternativerne var:
1. **Gendan postkassen og kør `Remove-CalendarEvents`** (ren EXO). Det virker kun, hvis brugeren er soft-deleted (under 30 dage) eller har en inaktiv postkasse. Der sendes aflysninger, også til eksterne. Ulempe: brugeren skal genoprettes og licenseres midlertidigt.
2. **Purview Compliance Search + Purge** (`Connect-IPPSSession`). Højst 10 elementer pr. postkasse pr. kørsel, ingen skelnen mellem fremtidige og gamle møder, og rollen "Search And Purge" er påkrævet.
3. **Graph** (valgt). Giver den mest præcise styring: kun fremtidige møder og gennemgang i CSV pr. møde.

## Graph-rettigheder
### Mulighed A: App-only (anbefalet ved jævnlig brug)
- Application permission **`Calendars.ReadWrite`** med admin consent. Til scanning alene er `Calendars.Read` nok.
- `User.Read.All` er ikke nødvendig, fordi bruger-ID'er (`ExternalDirectoryObjectId`) hentes fra EXO.
- Afgræns adgangen med **RBAC for Applications** i stedet for tenant-wide consent:
  ```powershell
  New-ServicePrincipal -AppId <AppId> -ObjectId <SP-ObjectId> -DisplayName "DepartedUserMeetings"
  New-ManagementScope -Name "UserMailboxes" -RecipientRestrictionFilter "RecipientTypeDetails -eq 'UserMailbox'"
  New-ManagementRoleAssignment -App <AppId> -Role "Application Calendars.ReadWrite" -CustomResourceScope "UserMailboxes"
  Test-ServicePrincipalAuthorization -Identity <AppId> -Resource <bruger@domæne.dk>
  ```
  Hvis rettigheden også er givet i Entra, gælder den stadig for alle postkasser, så den skal fjernes dér.
- Admin consent kræver Global Administrator eller Privileged Role Administrator.

### Mulighed B: Delegated (fravalgt)
- ~~Delegated scope `Calendars.ReadWrite.Shared`~~ – fravalgt 2026-12-03 til fordel for app-only (Mulighed A), så der ikke skal ændres kalenderrettigheder på alle postkasser.

## Opsætning (app-only, som valgt)
1. **App-registrering** i Entra med certifikat. Den private nøgle skal ligge i `CurrentUser\My` på maskinen, der kører scriptet.
2. **Graph application permission** `Calendars.ReadWrite` med admin consent (Global Admin / Privileged Role Admin).
3. **Anbefalet: Exchange RBAC for Applications** i stedet for tenant-wide consent:
   ```powershell
   New-ServicePrincipal -AppId <AppId> -ObjectId <EnterpriseApp ObjectId> -DisplayName 'DepartedUserMeetings'
   New-ManagementScope -Name 'UserMailboxes' -RecipientRestrictionFilter "RecipientTypeDetails -eq 'UserMailbox'"
   New-ManagementRoleAssignment -App <AppId> -Role 'Application Calendars.ReadWrite' -CustomResourceScope 'UserMailboxes'
   Test-ServicePrincipalAuthorization -Identity <AppId> -Resource <user@domain>
   ```
   Bemærk: hvis rettigheden også er givet i Entra, gælder den stadig tenant-wide og skal fjernes dér. RBAC-tildelinger ses ikke i token, så scriptet logger kun en advarsel, hvis scopet mangler.
4. **EXO app-only** (kun ved `-Organization`): permission `Exchange.ManageAsApp` på Office 365 Exchange Online + Entra-rollen Exchange Recipient Administrator (eller Global Reader til read-only enumeration).
5. **Interaktiv EXO** (uden `-Organization`): en admin med en recipient-read rolle.

### Exchange Online (begge muligheder)
- Interaktivt login: Exchange Recipient Administrator (til `Get-EXOMailbox` og `Get-Mailbox -SoftDeletedMailbox`).
- App-login til EXO: `Exchange.ManageAsApp` (Office 365 Exchange Online API) og Entra-rollen Exchange Recipient Administrator.

## Udkast til script: `Remove-DepartedUserMeetings.ps1`
Følger stilen i `Add-CalendarPermissions.ps1`: comment-based help, `Write-Log` med niveauer, log-fil med tidsstempel, modultjek og opsummering til sidst.

### Parametre
- Fælles: `-AppId`, `-CertificateThumbprint`, `-TenantId` (app-only) / `-UserPrincipalName`, `-Organization` (EXO), `-OutputPath`, `-LogPath`.
- **Scan** (`-Mode Scan`):
  - `-OrganizerAddress <string[]>` (påkrævet): SMTP- og/eller X500-adresser.
  - `-ResolveDeletedMailbox`: tilføjer aliaser og LegacyExchangeDN fra den soft-deleted eller inaktive postkasse.
  - `-Mailbox <string[]>`: valgfri afgrænsning.
  - `-IncludePast`: ellers medtages kun fremtidige møder og igangværende serier.
- **Remove** (`-Mode Remove`): `-InputCsv` og `-Execute`. Uden `-Execute` er det kun en prøvekørsel.

### Scan
1. Forbind til EXO og Graph.
2. Hent alle brugerpostkasser: `Get-EXOMailbox -RecipientTypeDetails UserMailbox -ResultSize Unlimited -Properties ExternalDirectoryObjectId`.
3. For hver postkasse:
   - kald `GET /users/{id}/events?$filter=organizer/emailAddress/address eq '...'` med `$select` og headeren `Prefer: IdType="ImmutableId"`;
   - følg `@odata.nextLink`, så alle sider kommer med.
4. Filtrer også på klientsiden:
   - `isOrganizer -eq $false`;
   - arrangørens adresse er blandt de angivne;
   - kun fremtidige møder og serier, der stadig kører.
5. Skriv en CSV (`;`, UTF-8 BOM) med kolonnerne `Delete` (Yes), `MailboxUPN`, `Subject`, `Organizer`, `Type`, `StartUtc`, `EndUtc`, `RecurrenceEnd`, `iCalUId`, `EventId`, `UserId`.

### Remove
1. Indlæs CSV'en og behold kun rækker, hvor `Delete` er `Yes`/`Ja`.
2. Slet hvert møde med `DELETE /users/{UserId}/events/{EventId}`:
   - 404 tæller som Skipped;
   - ved 429/503 ventes efter `Retry-After`, højst 3 forsøg.
3. Skriv en resultat-CSV og en opsummering.
- Når et seriesMaster slettes, fjernes hele serien fra brugerens kalender.

## Risici
- **Hypotese, der skal testes:** Når arrangørens postkasse er slettet, kan deltagernes kopier vise arrangøren som X500/LegacyExchangeDN i stedet for SMTP-adressen. Derfor findes `-ResolveDeletedMailbox`, og X500 kan angives manuelt.
- Der sendes ingen besked til deltagerne. Eksterne deltagere beholder mødet.
- Der laves ét Graph-kald pr. postkasse. Store tenants kan køres i batches med `-Mailbox`.

## Kundens svar (2026-12-03)
- Den fratrådtes postkasse er **slettet** – `Remove-CalendarEvents` kan derfor ikke bruges.
- ~~Delegated Graph (`Calendars.ReadWrite.Shared`)~~ → **Ændret til app-only 2026-12-03:** `Calendars.ReadWrite` (application) med certifikat, gerne afgrænset via Exchange RBAC for Applications. Der ændres ingen kalenderrettigheder på postkasserne, og Grant/Revoke-faserne er fjernet.
- **Kun møder, der løber ind i fremtiden** (rettet 2026-12-03): enkeltmøder, der slutter efter nu, og mødeserier uden slutdato, med et antal gentagelser eller med slutdato i dag eller senere. Gamle møder er lige meget. `-IncludePast` kan tage dem med, hvis det bliver nødvendigt.
- **Kun brugerpostkasser** (`RecipientTypeDetails UserMailbox`).
- Kører i **Azure Automation med managed identity**; ingen CSV i Automation – Scan er rapport i Output, Remove finder og sletter direkte (dry run uden Execute). Lokal kørsel med certifikat og CSV-gennemgang virker stadig.

## Åbne spørgsmål til kunden (besvaret)
1. **App-only eller delegated?** → Først delegated, men **besluttet app-only 2026-12-03** (`Calendars.ReadWrite` application, certifikat i CurrentUser\My).
2. Hvis delegated: Er det acceptabelt midlertidigt at give en admin-konto Editor-rettighed på alle brugeres kalendere? → Faldt bort med app-only.
3. Er det en engangsopgave, eller skal scriptet bruges ved hver fratrædelse? → Engangsopgave.
4. Hvor længe efter fratrædelsen køres scriptet? → Postkassen er allerede slettet.
5. Skal gamle møder også fjernes, eller kun fremtidige? → Kun fremtidige møder og igangværende serier (rettet fra "alle møder").

## Implementeret script: `Remove-DepartedUserMeetings.ps1`
Scriptet er bygget med to tilstande (`-Mode`) og to auth-metoder (`-AuthMethod`): **Certificate** (lokal kørsel, `-AppId`/`-TenantId`/`-CertificateThumbprint`) og **ManagedIdentity** (Azure Automation runbook, valgfri `-ManagedIdentityClientId` til user-assigned). Default er ManagedIdentity i Automation og Certificate lokalt.
1. **Scan** – forbinder til EXO (app-only med `-Organization`, managed identity eller interaktivt) for at hente postkasserne, scanner alle (eller udvalgte via `-Mailbox`) brugeres kalendere for fremtidige møder og igangværende serier oprettet af `-OrganizerAddress` (SMTP/X500) og/eller `-OrganizerName` (`-IncludePast` tager også gamle med). Lokalt eksporteres `DepartedUserMeetings_<tidsstempel>.csv` (med StartLocal/EndLocal) og evt. `ScanFailedMailboxes_<tidsstempel>.csv`. **I Automation:** ingen CSV – rapporten er MATCH-linjer og opsummering i job-Output, og fejlede postkasser logges som `FAILED MAILBOX: <upn> - <årsag>`.
2. **Remove** – med `-InputCsv` (kun lokalt) slettes rækker med `Delete=Yes`; **uden** `-InputCsv` køres samme scan, og matches slettes direkte med samme kriterier. Uden `-Execute` er det dry run (`DryRun`), og lokalt giver `-Execute -WhatIf` `WhatIf` uden sletning (`-WhatIf` kan ikke gives fra portalen – dry run er testen dér). Alle linjer logges med emne, dato og serie-slut. Resultat i `RemoveResult_<tidsstempel>.csv` (kun lokalt).

Andre parametre: `-Organization` (påkrævet ved ManagedIdentity når EXO bruges), `-UserPrincipalName`, `-Mailbox`, `-OrganizerName`, `-IncludePast`, `-OutputPath`, `-LogPath`.

Flow (lokalt): Scan (test først med `-Mailbox` på 1-2 postkasser) → gennemse CSV og log i Excel → Remove (dry run) → evt. Remove `-Execute -WhatIf` → Remove `-Execute` → fuld Scan uden `-Mailbox` for at verificere.
Flow (Automation): Scan (MATCH i Output) → Remove uden `-Execute` (WOULD DELETE i Output) → Remove `-Execute` → Scan igen til verifikation. Opsætning: se `README-AzureAutomation.md`.

## Test (når der er afklaring)
1. Opret en testbruger, som booker enkeltmøder og serier med 2-3 testbrugere.
2. Slet testbrugeren.
3. Kør Scan og kontroller CSV'en, især arrangørens adresseformat.
4. Kør Remove uden `-Execute`, derefter med `-Execute`, og kontroller i OWA, at møderne er væk.
5. Kør igen og kontroller, at 404 giver Skipped.

## Test med kundens eksempel
```powershell
$appId  = '<AppId>'
$tenant = '<TenantId>'
$thumb  = '<CertificateThumbprint>'

# 1) Scan 1-2 test-postkasser først
.\Remove-DepartedUserMeetings.ps1 -Mode Scan -AppId $appId -TenantId $tenant -CertificateThumbprint $thumb `
    -Organization '<tenant>.onmicrosoft.com' `
    -OrganizerAddress '<fratrådt@domæne.dk>','/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP (...)/CN=RECIPIENTS/CN=<x500>' `
    -OrganizerName '<Fratrådt Navn>' -Mailbox '<test1@domæne.dk>','<test2@domæne.dk>'

# 2) Gennemse DepartedUserMeetings_*.csv og loggen

# 3) Dry run
.\Remove-DepartedUserMeetings.ps1 -Mode Remove -AppId $appId -TenantId $tenant -CertificateThumbprint $thumb `
    -InputCsv '.\DepartedUserMeetings_<tidsstempel>.csv'

# 4) WhatIf
.\Remove-DepartedUserMeetings.ps1 -Mode Remove -AppId $appId -TenantId $tenant -CertificateThumbprint $thumb `
    -InputCsv '.\DepartedUserMeetings_<tidsstempel>.csv' -Execute -WhatIf

# 5) Slet for real
.\Remove-DepartedUserMeetings.ps1 -Mode Remove -AppId $appId -TenantId $tenant -CertificateThumbprint $thumb `
    -InputCsv '.\DepartedUserMeetings_<tidsstempel>.csv' -Execute

# 6) Verificér: fuld Scan uden -Mailbox
.\Remove-DepartedUserMeetings.ps1 -Mode Scan -AppId $appId -TenantId $tenant -CertificateThumbprint $thumb `
    -Organization '<tenant>.onmicrosoft.com' -OrganizerAddress '<fratrådt@domæne.dk>' -OrganizerName '<Fratrådt Navn>'
```

Som **runbook i Azure Automation** (opsætning: `README-AzureAutomation.md`) bruges samme flow med parametre i portalen (`OrganizerAddress=['fratrådt@domæne.dk','/O=...']`, switches som True/False):
1. `Mode=Scan`, `Organization='<tenant>.onmicrosoft.com'`, `Mailbox=['test1@domæne.dk']` → kontrollér MATCH-linjer i job-Output.
2. `Mode=Remove`, `Execute=False` → WOULD DELETE i Output (dry run; `-WhatIf` kan ikke gives fra portalen).
3. `Mode=Remove`, `Execute=True` → Deleted/Skipped i Output.
4. `Mode=Scan` igen for at verificere.
