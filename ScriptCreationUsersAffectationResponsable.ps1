<#
    Provision-NexalioUsers.ps1
    -----------------------------------------------------------------------
    Cree les 20 comptes Nexalio dans Microsoft Entra ID PUIS definit les
    responsables (manager) -- en une seule execution, sans passer par
    l'import CSV du portail (qui reste bloque sur "WaitingForFileInput").

    Idempotent : un compte deja present est ignore a la creation, mais son
    responsable est quand meme (re)defini. Tu peux donc relancer sans risque.

    Prerequis :
      - Role Administrateur general (ou Administrateur d'utilisateurs).
      - Module Microsoft.Graph (le script l'installe sinon).

    Usage :
      pwsh ./Provision-NexalioUsers.ps1
      pwsh ./Provision-NexalioUsers.ps1 -TenantDomain "WWLx068917.onmicrosoft.com"
    -----------------------------------------------------------------------
#>

[CmdletBinding()]
param(
    [string]$TenantDomain = "WWLx068917.onmicrosoft.com",
    [string]$InitialPassword = "Nexalio!2026"
)

# --- 1. Module Microsoft Graph -------------------------------------------
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
    Write-Host "Installation du module Microsoft.Graph (utilisateur courant)..." -ForegroundColor Yellow
    Install-Module Microsoft.Graph -Scope CurrentUser -Force -AllowClobber
}
Import-Module Microsoft.Graph.Users -ErrorAction Stop

# --- 2. Connexion (permission minimale) ----------------------------------
Connect-MgGraph -Scopes "User.ReadWrite.All" -NoWelcome

# --- 3. Les 20 collaborateurs (Prenom, Nom, stem UPN, poste, service, manager) ---
# ManagerStem = "" signifie aucun responsable (Claire, la DG).
$people = @(
    [pscustomobject]@{P="Claire"; N="Dubois";   Stem="claire.dubois";   Job="Directrice générale";            Dept="Direction"; Mgr=""}
    [pscustomobject]@{P="Antoine";N="Lefèvre";   Stem="antoine.lefevre"; Job="Directeur des opérations";       Dept="Direction"; Mgr="claire.dubois"}
    [pscustomobject]@{P="Karim";  N="Benali";    Stem="karim.benali";    Job="Responsable IT";                 Dept="IT";        Mgr="claire.dubois"}
    [pscustomobject]@{P="Julie";  N="Martin";    Stem="julie.martin";    Job="Technicienne support";           Dept="IT";        Mgr="karim.benali"}
    [pscustomobject]@{P="Thomas"; N="Leroy";     Stem="thomas.leroy";    Job="Développeur";                    Dept="IT";        Mgr="karim.benali"}
    [pscustomobject]@{P="Sarah";  N="Nguyen";    Stem="sarah.nguyen";    Job="Développeuse";                   Dept="IT";        Mgr="karim.benali"}
    [pscustomobject]@{P="Omar";   N="Diallo";    Stem="omar.diallo";     Job="Administrateur systèmes junior"; Dept="IT";        Mgr="karim.benali"}
    [pscustomobject]@{P="Mehdi";  N="Kaci";      Stem="mehdi.kaci";      Job="Alternant IT";                   Dept="IT";        Mgr="karim.benali"}
    [pscustomobject]@{P="Sophie"; N="Bernard";   Stem="sophie.bernard";  Job="Responsable RH";                 Dept="RH";        Mgr="claire.dubois"}
    [pscustomobject]@{P="Nadia";  N="Cherif";    Stem="nadia.cherif";    Job="Chargée de recrutement";         Dept="RH";        Mgr="sophie.bernard"}
    [pscustomobject]@{P="Paul";   N="Girard";    Stem="paul.girard";     Job="Gestionnaire paie & ADP";        Dept="RH";        Mgr="sophie.bernard"}
    [pscustomobject]@{P="Léa";    N="Fontaine";  Stem="lea.fontaine";    Job="Alternante RH";                  Dept="RH";        Mgr="sophie.bernard"}
    [pscustomobject]@{P="Lucas";  N="Moreau";    Stem="lucas.moreau";    Job="Responsable marketing";          Dept="Marketing"; Mgr="claire.dubois"}
    [pscustomobject]@{P="Emma";   N="Petit";     Stem="emma.petit";      Job="Community manager";              Dept="Marketing"; Mgr="lucas.moreau"}
    [pscustomobject]@{P="Hugo";   N="Garnier";   Stem="hugo.garnier";    Job="Designer";                       Dept="Marketing"; Mgr="lucas.moreau"}
    [pscustomobject]@{P="Camille";N="Roux";      Stem="camille.roux";    Job="Cheffe de projet digital";       Dept="Marketing"; Mgr="lucas.moreau"}
    [pscustomobject]@{P="Yasmine";N="Alaoui";    Stem="yasmine.alaoui";  Job="Growth marketer";                Dept="Marketing"; Mgr="lucas.moreau"}
    [pscustomobject]@{P="Nicolas";N="Blanc";     Stem="nicolas.blanc";   Job="Rédacteur";                      Dept="Marketing"; Mgr="lucas.moreau"}
    [pscustomobject]@{P="Chloé";  N="Perrin";    Stem="chloe.perrin";    Job="Consultante SEO";                Dept="Marketing"; Mgr="lucas.moreau"}
    [pscustomobject]@{P="Maxime"; N="Dupont";    Stem="maxime.dupont";   Job="Chargé d'événementiel";          Dept="Marketing"; Mgr="lucas.moreau"}
)

# --- 4. PASSE 1 : creation des comptes (idempotent) ----------------------
Write-Host "`n=== Creation des comptes ===" -ForegroundColor Cyan
$created = 0; $skipped = 0; $failed = 0
foreach ($u in $people) {
    $upn = "$($u.Stem)@$TenantDomain"
    $existing = Get-MgUser -UserId $upn -ErrorAction SilentlyContinue
    if ($existing) {
        Write-Host ("  = deja present : {0}" -f $upn) -ForegroundColor DarkGray
        $skipped++
        continue
    }
    try {
        $pwd = @{ Password = $InitialPassword; ForceChangePasswordNextSignIn = $true }
        New-MgUser -DisplayName "$($u.P) $($u.N)" `
                   -UserPrincipalName $upn `
                   -MailNickname $u.Stem `
                   -AccountEnabled:$true `
                   -PasswordProfile $pwd `
                   -GivenName $u.P -Surname $u.N `
                   -JobTitle $u.Job -Department $u.Dept `
                   -UsageLocation "FR" | Out-Null
        Write-Host ("  + cree : {0}" -f $upn) -ForegroundColor Green
        $created++
    }
    catch {
        Write-Host ("  ! ECHEC {0} : {1}" -f $upn, $_.Exception.Message) -ForegroundColor Red
        $failed++
    }
}
Write-Host ("Creation : {0} cree(s), {1} ignore(s), {2} echec(s)." -f $created, $skipped, $failed) -ForegroundColor Cyan

# Laisser Entra propager les nouveaux objets avant de lier les managers
Start-Sleep -Seconds 10

# --- 5. PASSE 2 : definition des responsables ----------------------------
Write-Host "`n=== Definition des responsables ===" -ForegroundColor Cyan
$idCache = @{}
function Get-Id([string]$stem) {
    if ($idCache.ContainsKey($stem)) { return $idCache[$stem] }
    $id = (Get-MgUser -UserId "$stem@$TenantDomain" -Property Id -ErrorAction Stop).Id
    $idCache[$stem] = $id; return $id
}
$mok = 0; $mko = 0
foreach ($u in $people | Where-Object { $_.Mgr -ne "" }) {
    $upn = "$($u.Stem)@$TenantDomain"
    try {
        $mgrId = Get-Id $u.Mgr
        $ref = @{ "@odata.id" = "https://graph.microsoft.com/v1.0/users/$mgrId" }
        Set-MgUserManagerByRef -UserId $upn -BodyParameter $ref -ErrorAction Stop
        Write-Host ("  {0,-22} -> {1}" -f $u.Stem, $u.Mgr) -ForegroundColor Green
        $mok++
    }
    catch {
        Write-Host ("  ECHEC {0,-16} : {1}" -f $u.Stem, $_.Exception.Message) -ForegroundColor Red
        $mko++
    }
}
Write-Host ("Managers : {0} defini(s), {1} echec(s)." -f $mok, $mko) -ForegroundColor Cyan

# --- 6. Verification ------------------------------------------------------
Write-Host "`n=== Verification (compte -> responsable) ===" -ForegroundColor Cyan
foreach ($u in $people) {
    $upn = "$($u.Stem)@$TenantDomain"
    $mgr = Get-MgUserManager -UserId $upn -ErrorAction SilentlyContinue
    $mgrUpn = if ($mgr) { $mgr.AdditionalProperties.userPrincipalName } else { "(aucun)" }
    Write-Host ("  {0,-40} -> {1}" -f $upn, $mgrUpn)
}

Disconnect-MgGraph | Out-Null
Write-Host "`nTermine." -ForegroundColor Cyan
