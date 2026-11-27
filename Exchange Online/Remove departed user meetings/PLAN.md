---
agent: devin-local
created: 2026-11-27
status: Afventer svar fra kunden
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

### Mulighed B: Delegated (kan bruges ved en engangsopgave)
- Delegated scope **`Calendars.ReadWrite.Shared`**, f.eks. via `Connect-MgGraph -Scopes Calendars.ReadWrite.Shared` (Microsoft Graph Command Line Tools, ingen egen app-registrering).
- Den, der kører scriptet, skal have rettigheder i Exchange på **hver** brugerpostkasse. Admin-roller giver ikke adgang til kalenderindhold.
  - **Editor på kalendermappen** (`Add-MailboxFolderPermission`). Det er mindst mulig adgang. Logikken til at finde kalendermappen uanset sprog findes i `Add-CalendarPermissions.ps1` (`Get-CalendarFolderPath`).
  - eller **FullAccess** (`Add-MailboxPermission -AutoMapping $false`). Bredere adgang, og det skal testes, at Graph respekterer det.
- Ulemper:
  - tusindvis af rettighedsændringer, som logges i auditloggen;
  - op til cirka 1 times ventetid, før rettighederne slår igennem;
  - personlig konto med bred adgang i hele perioden;
  - rettighederne skal fjernes bagefter (en ekstra fase i scriptet);
  - token-udløb under lange kørsler.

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

## Åbne spørgsmål til kunden
1. **App-only eller delegated?** Må der oprettes en app-registrering med `Calendars.ReadWrite` (application), afgrænset via RBAC for Applications, og kan der gives admin consent?
2. Hvis delegated: Er det acceptabelt midlertidigt at give en admin-konto Editor-rettighed på alle brugeres kalendere?
3. Er det en engangsopgave, eller skal scriptet bruges ved hver fratrædelse?
4. Hvor længe efter fratrædelsen køres scriptet? Under 30 dage, hvor postkassen stadig er soft-deleted? Har postkasserne hold, så de bliver inaktive?
5. Skal gamle møder også fjernes, eller kun fremtidige?

## Test (når der er afklaring)
1. Opret en testbruger, som booker enkeltmøder og serier med 2-3 testbrugere.
2. Slet testbrugeren.
3. Kør Scan og kontroller CSV'en, især arrangørens adresseformat.
4. Kør Remove uden `-Execute`, derefter med `-Execute`, og kontroller i OWA, at møderne er væk.
5. Kør igen og kontroller, at 404 giver Skipped.
