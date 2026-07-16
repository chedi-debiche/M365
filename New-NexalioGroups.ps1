<#
    New-NexalioGroups.ps1
    -----------------------------------------------------------------------
    Cree les groupes Nexalio (hors M365-IT, cree a la main dans le portail)
    et y place proprietaires + membres, via Microsoft Graph.

      - M365-RH, M365-MKT      : groupes Microsoft 365 (collaboration)
      - SEC-Admins-IT          : groupe de securite (cible des roles admin)
      - SEC-MFA-Pilote         : groupe de securite (pilote MFA/CA)
      - SEC-Tous-Employes      : groupe de securite DYNAMIQUE (Entra P1)
                                 regle : user.accountEnabled -eq true

    Idempotent : un groupe/membre deja present est ignore. Rejouable.

    Usage :
      pwsh ./New-NexalioGroups.ps1
      pwsh ./New-NexalioGroups.ps1 -TenantDomain "WWLx068917.onmicrosoft.com"
    -----------------------------------------------------------------------
#>

[CmdletBinding()]
param(
    [string]$TenantDomain = "WWLx068917.onmicrosoft.com"
)

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Groups)) {
    Write-Host "Installation du module Microsoft.Graph..." -ForegroundColor Yellow
    Install-Module Microsoft.Graph -Scope CurrentUser -Force -AllowClobber
}
Import-Module Microsoft.Graph.Groups -ErrorAction Stop
Import-Module Microsoft.Graph.Users  -ErrorAction Stop

Connect-MgGraph -Scopes "Group.ReadWrite.All","User.Read.All" -NoWelcome

# --- Resolution ID utilisateur (avec cache) ------------------------------
$idCache = @{}
function Get-UserId([string]$stem) {
    if ($idCache.ContainsKey($stem)) { return $idCache[$stem] }
    $id = (Get-MgUser -UserId "$stem@$TenantDomain" -Property Id -ErrorAction Stop).Id
    $idCache[$stem] = $id; return $id
}

# --- Creer un groupe s'il n'existe pas, renvoyer son ID ------------------
function Get-OrCreateGroup {
    param([string]$Name,[string]$Desc,[string]$Kind,[string]$Rule)
    $g = Get-MgGroup -Filter "displayName eq '$Name'" -ErrorAction SilentlyContinue
    if ($g) { Write-Host ("  = groupe deja present : {0}" -f $Name) -ForegroundColor DarkGray; return $g.Id }

    switch ($Kind) {
        "M365" {
            $g = New-MgGroup -DisplayName $Name -MailNickname $Name -Description $Desc `
                             -MailEnabled:$true -SecurityEnabled:$false -GroupTypes "Unified"
        }
        "SEC" {
            $g = New-MgGroup -DisplayName $Name -MailNickname $Name -Description $Desc `
                             -MailEnabled:$false -SecurityEnabled:$true
        }
        "DYN" {
            $g = New-MgGroup -DisplayName $Name -MailNickname $Name -Description $Desc `
                             -MailEnabled:$false -SecurityEnabled:$true `
                             -GroupTypes "DynamicMembership" `
                             -MembershipRule $Rule -MembershipRuleProcessingState "On"
        }
    }
    Write-Host ("  + groupe cree : {0} ({1})" -f $Name, $Kind) -ForegroundColor Green
    Start-Sleep -Seconds 5   # laisser l'objet se propager avant d'ajouter des membres
    return $g.Id
}

function Add-MemberIfMissing([string]$gid,[string]$stem) {
    $uid = Get-UserId $stem
    $current = (Get-MgGroupMember -GroupId $gid -All | Select-Object -ExpandProperty Id)
    if ($current -contains $uid) { return }
    New-MgGroupMemberByRef -GroupId $gid -BodyParameter `
        @{ "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$uid" }
    Write-Host ("      membre + {0}" -f $stem) -ForegroundColor Green
}

function Add-OwnerIfMissing([string]$gid,[string]$stem) {
    $uid = Get-UserId $stem
    $current = (Get-MgGroupOwner -GroupId $gid -All | Select-Object -ExpandProperty Id)
    if ($current -contains $uid) { return }
    New-MgGroupOwnerByRef -GroupId $gid -BodyParameter `
        @{ "@odata.id" = "https://graph.microsoft.com/v1.0/users/$uid" }
    Write-Host ("      proprietaire + {0}" -f $stem) -ForegroundColor Green
}

# --- 1. Groupes Microsoft 365 (collaboration) ----------------------------
Write-Host "`n=== Groupes Microsoft 365 ===" -ForegroundColor Cyan
$m365 = @(
    @{ Name="M365-RH";  Owner="sophie.bernard";
       Members=@("sophie.bernard","nadia.cherif","paul.girard","lea.fontaine");
       Desc="Collaboration du pole RH (Teams + SharePoint)" }
    @{ Name="M365-MKT"; Owner="lucas.moreau";
       Members=@("lucas.moreau","emma.petit","hugo.garnier","camille.roux","yasmine.alaoui","nicolas.blanc","chloe.perrin","maxime.dupont");
       Desc="Collaboration du pole Marketing (Teams + SharePoint)" }
)
foreach ($grp in $m365) {
    $gid = Get-OrCreateGroup -Name $grp.Name -Desc $grp.Desc -Kind "M365"
    Add-OwnerIfMissing $gid $grp.Owner
    foreach ($m in $grp.Members) { Add-MemberIfMissing $gid $m }
}

# --- 2. Groupes de securite (assignes) -----------------------------------
Write-Host "`n=== Groupes de securite ===" -ForegroundColor Cyan
$sec = @(
    @{ Name="SEC-Admins-IT";  Members=@("karim.benali");
       Desc="Administrateurs IT - cible des roles et politiques admin (ajouter adm.karim en etape E)" }
    @{ Name="SEC-MFA-Pilote"; Members=@("karim.benali","julie.martin","sophie.bernard","lucas.moreau");
       Desc="Pilote MFA / acces conditionnel avant generalisation" }
)
foreach ($grp in $sec) {
    $gid = Get-OrCreateGroup -Name $grp.Name -Desc $grp.Desc -Kind "SEC"
    foreach ($m in $grp.Members) { Add-MemberIfMissing $gid $m }
}

# --- 3. Groupe de securite DYNAMIQUE (Entra P1) --------------------------
Write-Host "`n=== Groupe dynamique ===" -ForegroundColor Cyan
$null = Get-OrCreateGroup -Name "SEC-Tous-Employes" `
    -Desc "Tous les collaborateurs actifs - groupe dynamique (Entra ID P1)" `
    -Kind "DYN" -Rule "user.accountEnabled -eq true"
Write-Host "  (l'appartenance dynamique se peuple automatiquement, patienter quelques minutes)" -ForegroundColor DarkGray

# --- 4. Recapitulatif -----------------------------------------------------
Write-Host "`n=== Recapitulatif des groupes Nexalio ===" -ForegroundColor Cyan
Get-MgGroup -All | Where-Object { $_.DisplayName -match '^(M365|SEC)-' } |
    Sort-Object DisplayName |
    Select-Object DisplayName,
        @{n="Type";e={ if ($_.GroupTypes -contains "Unified") {"Microsoft 365"}
                        elseif ($_.GroupTypes -contains "DynamicMembership") {"Securite (dynamique)"}
                        else {"Securite"} }},
        MailNickname |
    Format-Table -AutoSize

Disconnect-MgGraph | Out-Null
Write-Host "Termine." -ForegroundColor Cyan
