<#
- CREATION AUTOMATISEE D'UTILISATEURS DANS L'AD 

    -> Importe des utilisateurs depuis un fichier CSV
    -> Valide toutes les données avant création
    -> Génère automatiquement samAccountName et UPN uniques avec gestion des collisions
    -> Normalise les caractères spéciaux (accents, espaces, apostrophes)
    -> Ajoute les utilisateurs aux groupes selon leur profil
    -> Génère un rapport détaillé des opérations 


- NOTES 

    Auteur :  Solène Anceret
    Date : :12/02/2026
    Version : 3.0
    Révisions :
        - 1.0 (15/01/2026) : Version initiale
        - 2.0 (18/01/2026) : Ajout du mode WhatIf
        - 3.0 (12/02/2026) : Ajout de la fonction de vérification des doublons sur l'ensemble de l'AD 
   

#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [string]$CsvPath = "C:\SCRIPTS\AD-CreateUser.csv",
    
    [Parameter(Mandatory=$false)]
    [switch]$WhatIf
)

#================================================================================================
#  CONFIGURATION
#================================================================================================

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Configuration centralisée
$Config = @{
    UpnDomain    = "VotreDomaine.local"
    MailDomain   = "VotreDomaine.fr"
    CsvDelimiter = ";"
}

# Import Active Directory module for running AD cmdlets
Import-Module activedirectory

# Defini la liste des groupes auquel l'utilisateur doit être ajouté selon le profil renseigné dans le csv

$ProfileGroupMap = @{
    "IT" = @(
        "G_IT_All"
    )

    "ADMIN" = @(
        "G_IT_All",
	    "G_IT_Admin"
    )
}

#================================================================================================
#  FONCTIONS UTILITAIRES
#================================================================================================

#Paramètres Visuels ( Affiche un message formaté avec couleur et préfixe)
function Write-ColorMessage {
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('Info','Success','Warning','Error')]
        [string]$Type = 'Info'
    )
    
    $colors = @{
        'Info'    = 'Cyan'
        'Success' = 'Green'
        'Warning' = 'Yellow'
        'Error'   = 'Red'
    }
    
    $prefixes = @{
        'Info'    = '[INFO]'
        'Success' = '[OK  ]'
        'Warning' = '[WARN]'
        'Error'   = '[ERR ]'
    }
    
    Write-Host "$($prefixes[$Type]) $Message" -ForegroundColor $colors[$Type]
}

#Paramètres de normalisation des caractères spéciaux
function Normalize-IdPart {
    param([Parameter(Mandatory)][string]$Text)

    # Minuscule + trim
    $t = $Text.Trim().ToLowerInvariant()

    # Remplace espace/apostrophe par rien (tu peux aussi mettre '-' si tu préfères)
    $t = $t -replace "[\s']", ""

    # Enlève les accents (é -> e, ç -> c, etc.)
    $t = $t.Normalize([Text.NormalizationForm]::FormD)
    $t = -join ($t.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne 'NonSpacingMark' })
    $t = $t.Normalize([Text.NormalizationForm]::FormC)

    # Garde uniquement lettres a-z et chiffres (au cas où)
    $t = $t -replace "[^a-z0-9]", ""

    return $t
}

#Paramètres UPN
function Test-UpnExists {
    param([Parameter(Mandatory)][string]$Upn)

    # Renvoie $true si un utilisateur avec cet UPN existe
    return [bool](Get-ADUser -Filter "UserPrincipalName -eq '$Upn'" -ErrorAction SilentlyContinue)
}

#Paramètres SAM
function Test-SamExists {
    param([Parameter(Mandatory)][string]$sam)

    return [bool](Get-ADUser -Filter "samAccountName -eq '$sam'" -ErrorAction SilentlyContinue)
}

#Paramètres de génération d'identifiants unique (UPN / SAM) + incrémentation intelligente
function Test-IdentityExists {
    param(
        [Parameter(Mandatory)][string]$FirstName,
        [Parameter(Mandatory)][string]$LastName
    )

    # Rechercher utilisateur avec GivenName ET Surname identiques
    $existingUser = Get-ADUser -Filter "GivenName -eq '$FirstName' -and Surname -eq '$LastName'" -ErrorAction SilentlyContinue
    
    if ($existingUser) {
        return @{
            Exists = $true
            User = $existingUser
        }
    }
    
    return @{
        Exists = $false
        User = $null
    }
}
function Get-UniqueIdentifier {
    param(
        [Parameter(Mandatory)][string]$FirstName,
        [Parameter(Mandatory)][string]$LastName,
        [Parameter(Mandatory)][ValidateSet('UPN','Sam')]
        [string]$Type,
        [string]$Domain = ""
    )

    $fn = Normalize-IdPart $FirstName
    $ln = Normalize-IdPart $LastName

    if ([string]::IsNullOrWhiteSpace($fn) -or [string]::IsNullOrWhiteSpace($ln)) {
        throw "Impossible de générer l'identifiant : prénom/nom vide après normalisation."
    }

    # Essai incrémental : p.dupont, pi.dupont, pie.dupont, etc.
    for ($i = 1; $i -le $fn.Length; $i++) {
        $prefix = $fn.Substring(0, $i)
        $candidate = "$prefix.$ln"
        
        # Pour samAccountName : limite 20 caractères
        if ($Type -eq 'Sam') {
            if ($candidate.Length -gt 20) {
                $candidate = $candidate.Substring(0, 20).TrimEnd('.')
            }
            
            if (-not (Test-SamExists $candidate)) {
                return $candidate
            }
        }
        # Pour UPN : ajouter domaine
        elseif ($Type -eq 'UPN') {
            $upn = "$candidate@$Domain"
            if (-not (Test-UpnExists $upn)) {
                return $upn
            }
        }
    }

    throw "Impossible de générer un identifiant unique pour $FirstName $LastName (toutes les variantes sont prises)."
}

function Test-ADOrganizationalUnit {
    param([Parameter(Mandatory)][string]$DistinguishedName)
    
    try {
        $null = Get-ADOrganizationalUnit -Identity $DistinguishedName -ErrorAction Stop
        return $true
    }
    catch {
        return $false
    }
}

#================================================================================================
#  VALIDATION ET IMPORT CSV
#================================================================================================

Write-ColorMessage "Démarrage du script de création d'utilisateurs AD" -Type Info
Write-Host ""

# Vérifier fichier CSV
if (-not (Test-Path $CsvPath)) {
    Write-ColorMessage "Fichier CSV introuvable : $CsvPath" -Type Error
    exit 1
}

# Importer CSV
try {
    $ADUsers = Import-Csv $CsvPath -Delimiter $Config.CsvDelimiter -ErrorAction Stop
    Write-ColorMessage "CSV importé : $($ADUsers.Count) ligne(s)" -Type Success
}
catch {
    Write-ColorMessage "Erreur lors de l'import CSV : $($_.Exception.Message)" -Type Error
    exit 1
}

if ($ADUsers.Count -eq 0) {
    Write-ColorMessage "Le fichier CSV est vide !" -Type Error
    exit 1
}

Write-Host ""
Write-ColorMessage "Phase 1 : Validation des données..." -Type Info
Write-Host ""

#================================================================================================
#  PHASE 1 : VALIDATION
#================================================================================================

$ValidUsers = @()
$ValidationErrors = @()
$lineNumber = 1

foreach ($User in $ADUsers) {
    $lineNumber++
    $hasError = $false
    $userErrors = @()
    
    # Extraction données
    $Firstname = $User.GivenName
    $Lastname  = $User.SurName
    $OU        = $User.OU
    $Profil    = $User.Profil
    $Password  = $User.Password

    # Nettoyer les espaces si valeur présente
    if ($Firstname) { $Firstname = $Firstname.Trim() }
    if ($Lastname)  { $Lastname  = $Lastname.Trim() }
    if ($OU)        { $OU        = $OU.Trim() }
    if ($Profil)    { $Profil    = $Profil.Trim() }
    
    # Construction d'un identifiant temporaire pour les messages
    $userLabel = if ($Firstname -and $Lastname) { 
        "$Firstname $Lastname" 
    } else { 
        "Ligne $lineNumber" 
    }
    
    # Validation prénom/nom
    if ([string]::IsNullOrWhiteSpace($Firstname)) {
        $userErrors += "Prénom manquant"
        $hasError = $true
    }
    if ([string]::IsNullOrWhiteSpace($Lastname)) {
        $userErrors += "Nom manquant"
        $hasError = $true
    }
    
    # Validation OU
    if ([string]::IsNullOrWhiteSpace($OU)) {
        $userErrors += "OU manquante"
        $hasError = $true
    }
    elseif (-not (Test-ADOrganizationalUnit $OU)) {
        $userErrors += "OU introuvable dans AD : $OU"
        $hasError = $true
    }
    # Vérification doublon d'identité (même prénom + nom)
    if ($Firstname -and $Lastname) {
        $identityCheck = Test-IdentityExists -FirstName $Firstname -LastName $Lastname
        if ($identityCheck.Exists) {
            $existingUser = $identityCheck.User
            $userErrors += "DOUBLON D'IDENTITÉ : Un utilisateur '$Firstname $Lastname' existe déjà (sam: $($existingUser.SamAccountName))"
            $hasError = $true
        }
    }
    # Validation profil
    if ([string]::IsNullOrWhiteSpace($Profil)) {
        $userErrors += "Profil manquant"
        $hasError = $true
    }
    elseif (-not $ProfileGroupMap.ContainsKey($Profil)) {
        $userErrors += "Profil inconnu : '$Profil' (Profils valides: $($ProfileGroupMap.Keys -join ', '))"
        $hasError = $true
    }
    else {
    # Validation des groupes AD pour ce profil
    $GroupList = $ProfileGroupMap[$Profil]
    
    if ($GroupList.Count -gt 0) {
        foreach ($Group in $GroupList) {
            if (-not (Get-ADGroup -Filter "Name -eq '$Group'" -ErrorAction SilentlyContinue)) {
                $userErrors += "Groupe AD introuvable : '$Group' (requis pour profil '$Profil')"
                $hasError = $true
            }
        }
    }
}
    
    # Validation mot de passe
    if ([string]::IsNullOrWhiteSpace($Password)) {
        $userErrors += "Mot de passe manquant"
        $hasError = $true
    }
    elseif ($Password.Length -lt 8) {
        $userErrors += "Mot de passe trop court (minimum 8 caractères)"
        $hasError = $true
    }
    
    # Génération et validation identifiants (seulement si prénom/nom OK)
    if (-not $hasError -or ($Firstname -and $Lastname)) {
        try {
            $sam = Get-UniqueIdentifier -FirstName $Firstname -LastName $Lastname -Type Sam
            $upn = Get-UniqueIdentifier -FirstName $Firstname -LastName $Lastname -Type UPN -Domain $Config.UpnDomain
            $mail = "$sam@$($Config.MailDomain)"
            
            # Stocker pour phase 2
            $User | Add-Member -NotePropertyName 'ComputedSam' -NotePropertyValue $sam -Force
            $User | Add-Member -NotePropertyName 'ComputedUpn' -NotePropertyValue $upn -Force
            $User | Add-Member -NotePropertyName 'ComputedMail' -NotePropertyValue $mail -Force
        }
        catch {
            $userErrors += "Génération identifiants impossible : $($_.Exception.Message)"
            $hasError = $true
        }
    }
    
    # Enregistrer résultat validation
    if ($hasError) {
        $ValidationErrors += "[Ligne $lineNumber] $userLabel :"
        foreach ($err in $userErrors) {
            $ValidationErrors += "  → $err"
        }
    }
    else {
        $ValidUsers += $User
    }
}

# Afficher erreurs de validation
if ($ValidationErrors.Count -gt 0) {
    Write-Host ""
    Write-ColorMessage "Erreurs de validation détectées :" -Type Error
    foreach ($err in $ValidationErrors) {
        Write-Host "  $err" -ForegroundColor Red
    }
    Write-Host ""
    Write-ColorMessage "Création annulée : corrigez les erreurs dans le CSV." -Type Error
    exit 1
}

Write-ColorMessage "Validation réussie : $($ValidUsers.Count) utilisateur(s) prêt(s) à être créé(s)" -Type Success


#================================================================================================
#  PHASE 2 : CREATION
#================================================================================================

Write-Host ""
Write-ColorMessage "Phase 2 : Création des utilisateurs..." -Type Info
Write-Host ""

if ($WhatIf) {
    Write-ColorMessage "MODE SIMULATION ACTIVÉ (WhatIf) - Aucune création réelle" -Type Warning
    Write-Host ""
}

$SuccessCount = 0
$FailureCount = 0
$CreationErrors = @()

foreach ($User in $ValidUsers) {

    # Extraction données
    $Firstname  = $User.GivenName
    $Lastname   = $User.Surname
    $OU         = $User.OU
    $Profil     = $User.Profil
    $Password   = $User.Password
    $Telephone  = $User.telephone
    $Matricule  = $User.matricule

    # Identifiants pré-calculés
    $sam  = $User.ComputedSam
    $upn  = $User.ComputedUpn
    $mail = $User.ComputedMail

    $DisplayName = "$Firstname $Lastname"

    try {
        # ===== MODE WHATIF : SIMULATION =====
        if ($WhatIf) {
            # 1. Vérifier samAccountName
            if (Test-SamExists $sam) {
                Write-ColorMessage "[SIMULATION] sam '$sam' déjà existant" -Type Error
                $FailureCount++
                $CreationErrors += "[$DisplayName] sam '$sam' déjà existant"
                continue
            }
    
            # 2. Vérifier UPN
            if (Test-UpnExists $upn) {
                Write-ColorMessage "[SIMULATION] UPN '$upn' déjà existant" -Type Error
                $FailureCount++
                $CreationErrors += "[$DisplayName] UPN '$upn' déjà existant"
                continue
            }
    
            # 3. Vérifier que l'OU existe toujours
            if (-not (Test-ADOrganizationalUnit $OU)) {
                Write-ColorMessage "[SIMULATION] OU '$OU' introuvable" -Type Error
                $FailureCount++
                $CreationErrors += "[$DisplayName] OU '$OU' introuvable"
                continue
            }
    
            # 4. Vérifier que les groupes existent toujours
            $GroupList = $ProfileGroupMap[$Profil]
            $missingGroups = @()
    
            foreach ($Group in $GroupList) {
                if (-not (Get-ADGroup -Filter "Name -eq '$Group'" -ErrorAction SilentlyContinue)) {
                    $missingGroups += $Group
                }
            }      
    
            if ($missingGroups.Count -gt 0) {
                Write-ColorMessage "[SIMULATION] Groupe(s) manquant(s) : $($missingGroups -join ', ')" -Type Error
                $FailureCount++
                $CreationErrors += "[$DisplayName] Groupe(s) manquant(s)"
                continue
            }
    
            # Si tout OK → Simuler création
            Write-Host "[SIMULATION] Création : $DisplayName" -ForegroundColor Yellow
            Write-Host "  sam=$sam | UPN=$upn | Mail=$mail" -ForegroundColor DarkGray
    
            # Simuler ajout aux groupes
            foreach ($Group in $GroupList) {
                Write-Host "  [SIMULATION] Ajout au groupe : $Group" -ForegroundColor DarkYellow
            }
    
            $SuccessCount++
        }
        # ===== MODE RÉEL : CRÉATION EFFECTIVE =====
        else {
            # Création utilisateur
            $newUserParams = @{
                SamAccountName        = $sam
                UserPrincipalName     = $upn
                Name                  = $DisplayName
                GivenName             = $Firstname
                Surname               = $Lastname
                DisplayName           = $DisplayName
                EmailAddress          = $mail
                Path                  = $OU
                Enabled               = $true
                AccountPassword       = (ConvertTo-SecureString $Password -AsPlainText -Force)
                ChangePasswordAtLogon = $false
                ErrorAction           = 'Stop'
            }

            # Ajouter propriétés optionnelles si présentes
            if ($Telephone) { $newUserParams['OfficePhone'] = $Telephone }
            if ($Matricule) { $newUserParams['EmployeeID']  = $Matricule }

            New-ADUser @newUserParams
            Write-ColorMessage "Créé : $DisplayName (sam=$sam)" -Type Success

            # Ajout aux groupes
            $GroupList = $ProfileGroupMap[$Profil]

            if ($GroupList.Count -gt 0) {
                foreach ($Group in $GroupList) {
                    try {
                        Add-ADGroupMember -Identity $Group -Members $sam -ErrorAction Stop
                        Write-Host "  [+] Ajouté au groupe : $Group" -ForegroundColor Cyan
                    }
                    catch {
                        Write-ColorMessage "  [!] Échec ajout au groupe '$Group' : $($_.Exception.Message)" -Type Warning
                        $CreationErrors += "[$DisplayName] Échec ajout au groupe '$Group'"
                    }
                }
            }
            
            $SuccessCount++
        }
    }
    catch {
        $FailureCount++
        $errorMsg = "[$DisplayName] Échec création : $($_.Exception.Message)"
        $CreationErrors += $errorMsg
        Write-ColorMessage $errorMsg -Type Error
    }
}
#================================================================================================
#  RAPPORT FINAL
#================================================================================================

Write-Host ""
Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan
Write-Host "                    RAPPORT FINAL                          " -ForegroundColor Cyan
Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan
Write-Host ""

if ($WhatIf) {
    Write-ColorMessage "MODE SIMULATION - Aucune modification réelle effectuée" -Type Warning
    Write-Host ""
}

Write-Host "Statistiques :" -ForegroundColor White
Write-Host "  • Lignes CSV validées  : $($ValidUsers.Count)" -ForegroundColor White
Write-Host "  • Créations réussies   : $SuccessCount" -ForegroundColor Green
Write-Host "  • Échecs               : $FailureCount" -ForegroundColor $(if ($FailureCount -gt 0) { 'Red' } else { 'Green' })
Write-Host ""

if ($CreationErrors.Count -gt 0) {
    Write-ColorMessage "Erreurs rencontrées :" -Type Warning
    foreach ($err in $CreationErrors) {
        Write-Host "  $err" -ForegroundColor Red
    }
    Write-Host ""
}

if ($SuccessCount -eq $ValidUsers.Count -and $FailureCount -eq 0) {
    Write-ColorMessage "Toutes les créations ont réussi !" -Type Success
}
elseif ($SuccessCount -gt 0) {
    Write-ColorMessage "Créations partiellement réussies" -Type Warning
}
else {
    Write-ColorMessage "Aucune création réussie" -Type Error
}

Write-Host ""
Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan

# Code de sortie
if ($FailureCount -eq 0) {
    exit 0
}
else {
    exit 1
}

