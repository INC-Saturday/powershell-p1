<#
.SYNOPSIS
    Crée des comptes utilisateurs Windows locaux à partir d'un nom/prénom ou de la liste CSV du service RH.

.DESCRIPTION
    Pour chaque employé, le script :
      1. construit l'identifiant au format "pnom" (initiale du prénom + nom, sans accents, en minuscules, 20 caractères max) ;
      2. vérifie que le compte n'existe pas déjà (sinon il est ignoré) ;
      3. génère un mot de passe temporaire aléatoire de 14 caractères (majuscule, minuscule, chiffre, caractère spécial) ;
      4. crée le compte avec New-LocalUser ;
      5. oblige l'utilisateur à changer son mot de passe à la première connexion ;
      6. ajoute le compte au groupe local (par défaut « Utilisateurs », retrouvé par son SID S-1-5-32-545,
         ce qui fonctionne sur un Windows en français comme en anglais) ;
      7. écrit chaque action dans un fichier journal (.log). Le mot de passe n'est JAMAIS écrit dans le journal.

    À la fin, le script affiche un récapitulatif (identifiant, nom complet, groupe, mot de passe temporaire, statut).

.PARAMETER Prenom
    Prénom de l'employé (mode unitaire).

.PARAMETER Nom
    Nom de famille de l'employé (mode unitaire).

.PARAMETER Groupe
    Groupe local dans lequel ajouter le compte. Par défaut : le groupe « Utilisateurs ».
    Le groupe doit exister.

.PARAMETER Description
    Description facultative du compte (ex. le service). 48 caractères max.

.PARAMETER CheminCsv
    Chemin d'un fichier CSV (séparateur « ; ») avec les colonnes Prenom;Nom et, en option, Description;Groupe.

.PARAMETER DossierJournal
    Dossier où écrire le fichier journal. Par défaut : sous-dossier « logs » à côté du script.

.EXAMPLE
    .\New-ComptesUtilisateurs.ps1 -Prenom "Jean" -Nom "Dupont"
    Crée le compte jdupont dans le groupe Utilisateurs.

.EXAMPLE
    .\New-ComptesUtilisateurs.ps1 -Prenom "Zoé" -Nom "Béguin" -Description "Service RH"
    Crée le compte zbeguin (accents retirés) avec une description.

.EXAMPLE
    .\New-ComptesUtilisateurs.ps1 -CheminCsv .\nouveaux-employes.csv
    Crée tous les comptes de la liste hebdomadaire du RH.

.NOTES
    Projet 1 — Cours 158 PowerShell, classe E2
    Auteur  : [Prénom Nom]
    Prérequis : Windows 10/11 ou Windows Server, Windows PowerShell 5.1, console lancée en administrateur.
#>

#Requires -Version 5.1
#Requires -RunAsAdministrator

[CmdletBinding(DefaultParameterSetName = 'Unitaire')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Unitaire', Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$Prenom,

    [Parameter(Mandatory = $true, ParameterSetName = 'Unitaire', Position = 1)]
    [ValidateNotNullOrEmpty()]
    [string]$Nom,

    [Parameter(ParameterSetName = 'Unitaire')]
    [string]$Groupe,

    [Parameter(ParameterSetName = 'Unitaire')]
    [ValidateLength(0, 48)]
    [string]$Description = '',

    [Parameter(Mandatory = $true, ParameterSetName = 'Csv')]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string]$CheminCsv,

    [string]$DossierJournal = (Join-Path -Path $PSScriptRoot -ChildPath 'logs')
)

# --- Vérification de l'environnement -------------------------------------------------
# Le module Microsoft.PowerShell.LocalAccounts est prévu pour Windows PowerShell 5.1.
if ($PSVersionTable.PSEdition -eq 'Core') {
    Write-Error "Ce script doit être lancé avec Windows PowerShell 5.1 (powershell.exe), pas PowerShell 7 (pwsh.exe)."
    exit 1
}

# SID du groupe intégré « Utilisateurs » / « Users » (identique quelle que soit la langue de Windows)
$SidGroupeUtilisateurs = 'S-1-5-32-545'

# --- Journal ------------------------------------------------------------------------
if (-not (Test-Path -Path $DossierJournal)) {
    New-Item -Path $DossierJournal -ItemType Directory | Out-Null
}
$FichierJournal = Join-Path -Path $DossierJournal -ChildPath ("creation-comptes_{0:yyyy-MM-dd}.log" -f (Get-Date))

function Write-Journal {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'OK', 'AVERTISSEMENT', 'ERREUR')][string]$Niveau = 'INFO'
    )
    $ligne = '{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}' -f (Get-Date), $Niveau, $Message
    Add-Content -Path $FichierJournal -Value $ligne -Encoding UTF8

    switch ($Niveau) {
        'OK'            { Write-Host $ligne -ForegroundColor Green }
        'AVERTISSEMENT' { Write-Host $ligne -ForegroundColor Yellow }
        'ERREUR'        { Write-Host $ligne -ForegroundColor Red }
        default         { Write-Host $ligne }
    }
}

# --- Fonctions utilitaires -----------------------------------------------------------
function Remove-Accents {
    # "Béguin" -> "Beguin", "Müller" -> "Muller"
    param([string]$Texte)
    $decompose = $Texte.Normalize([Text.NormalizationForm]::FormD)
    $resultat = New-Object -TypeName System.Text.StringBuilder
    foreach ($caractere in $decompose.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($caractere) -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$resultat.Append($caractere)
        }
    }
    return $resultat.ToString().Normalize([Text.NormalizationForm]::FormC)
}

function Get-Identifiant {
    # Format pnom : initiale du prénom + nom, minuscules, lettres/chiffres uniquement, 20 caractères max
    param([string]$Prenom, [string]$Nom)
    $p = (Remove-Accents -Texte $Prenom).ToLower() -replace '[^a-z0-9]', ''
    $n = (Remove-Accents -Texte $Nom).ToLower()    -replace '[^a-z0-9]', ''
    if ($p.Length -eq 0 -or $n.Length -eq 0) {
        throw "Impossible de construire un identifiant à partir de « $Prenom $Nom »."
    }
    $identifiant = $p.Substring(0, 1) + $n
    if ($identifiant.Length -gt 20) { $identifiant = $identifiant.Substring(0, 20) }
    return $identifiant
}

function New-MotDePasseTemporaire {
    # 14 caractères, au moins 1 majuscule, 1 minuscule, 1 chiffre, 1 caractère spécial.
    # Les caractères ambigus (0/O, 1/l/I) sont exclus pour faciliter la remise à l'employé.
    param([int]$Longueur = 14)

    $majuscules = 'ABCDEFGHJKLMNPQRSTUVWXYZ'
    $minuscules = 'abcdefghijkmnopqrstuvwxyz'
    $chiffres   = '23456789'
    $speciaux   = '!#$%&*+-=?@'
    $tous       = $majuscules + $minuscules + $chiffres + $speciaux

    $generateur = New-Object -TypeName System.Security.Cryptography.RNGCryptoServiceProvider
    function Get-CaractereAleatoire([string]$Jeu) {
        $octets = New-Object -TypeName 'byte[]' -ArgumentList 4
        $generateur.GetBytes($octets)
        $index = [BitConverter]::ToUInt32($octets, 0) % $Jeu.Length
        return $Jeu[$index]
    }

    $caracteres = New-Object -TypeName System.Collections.Generic.List[char]
    $caracteres.Add((Get-CaractereAleatoire $majuscules))
    $caracteres.Add((Get-CaractereAleatoire $minuscules))
    $caracteres.Add((Get-CaractereAleatoire $chiffres))
    $caracteres.Add((Get-CaractereAleatoire $speciaux))
    while ($caracteres.Count -lt $Longueur) {
        $caracteres.Add((Get-CaractereAleatoire $tous))
    }
    $generateur.Dispose()

    # Mélange pour que les 4 caractères obligatoires ne soient pas toujours au début
    return -join ($caracteres | Get-Random -Count $caracteres.Count)
}

function Resolve-Groupe {
    # Retourne l'objet groupe local, ou $null s'il n'existe pas
    param([string]$NomGroupe)
    if ([string]::IsNullOrWhiteSpace($NomGroupe)) {
        return Get-LocalGroup -SID $SidGroupeUtilisateurs
    }
    return Get-LocalGroup -Name $NomGroupe -ErrorAction SilentlyContinue
}

function New-CompteUtilisateur {
    param(
        [string]$Prenom,
        [string]$Nom,
        [string]$Groupe,
        [string]$Description
    )

    $resultat = [PSCustomObject]@{
        Identifiant          = ''
        NomComplet           = "$Prenom $Nom".Trim()
        Groupe               = ''
        MotDePasseTemporaire = ''
        Statut               = ''
    }

    try {
        $identifiant = Get-Identifiant -Prenom $Prenom -Nom $Nom
        $resultat.Identifiant = $identifiant

        # 1. Le compte existe-t-il déjà ?
        if (Get-LocalUser -Name $identifiant -ErrorAction SilentlyContinue) {
            Write-Journal -Niveau AVERTISSEMENT -Message "Le compte « $identifiant » existe déjà : ignoré."
            $resultat.Statut = 'Ignoré (existe déjà)'
            return $resultat
        }

        # 2. Le groupe existe-t-il ? (vérifié AVANT de créer le compte)
        $objetGroupe = Resolve-Groupe -NomGroupe $Groupe
        if (-not $objetGroupe) {
            Write-Journal -Niveau ERREUR -Message "Le groupe « $Groupe » n'existe pas : compte « $identifiant » non créé."
            $resultat.Statut = 'Erreur (groupe introuvable)'
            return $resultat
        }
        $resultat.Groupe = $objetGroupe.Name

        # 3. Création du compte
        $motDePasse = New-MotDePasseTemporaire
        $motDePasseSecurise = ConvertTo-SecureString -String $motDePasse -AsPlainText -Force

        $parametres = @{
            Name        = $identifiant
            FullName    = $resultat.NomComplet
            Password    = $motDePasseSecurise
            ErrorAction = 'Stop'
        }
        if ($Description) { $parametres.Description = $Description }
        New-LocalUser @parametres | Out-Null
        Write-Journal -Niveau OK -Message "Compte « $identifiant » ($($resultat.NomComplet)) créé."

        # 4. Changement de mot de passe obligatoire à la première connexion
        #    (New-LocalUser n'a pas d'option pour cela, on passe par l'objet ADSI du compte)
        $compteAdsi = [ADSI]"WinNT://$env:COMPUTERNAME/$identifiant,user"
        $compteAdsi.PasswordExpired = 1
        $compteAdsi.SetInfo()
        Write-Journal -Message "Compte « $identifiant » : changement de mot de passe obligatoire à la première connexion."

        # 5. Ajout au groupe
        try {
            Add-LocalGroupMember -Group $objetGroupe -Member $identifiant -ErrorAction Stop
            Write-Journal -Message "Compte « $identifiant » ajouté au groupe « $($objetGroupe.Name) »."
        }
        catch [Microsoft.PowerShell.Commands.MemberExistsException] {
            Write-Journal -Message "Compte « $identifiant » déjà membre du groupe « $($objetGroupe.Name) »."
        }

        $resultat.MotDePasseTemporaire = $motDePasse
        $resultat.Statut = 'Créé'
    }
    catch {
        Write-Journal -Niveau ERREUR -Message "Échec pour « $($resultat.NomComplet) » : $($_.Exception.Message)"
        $resultat.Statut = 'Erreur'
    }

    return $resultat
}

# --- Programme principal -------------------------------------------------------------
Write-Journal -Message "=== Début de l'exécution (mode $($PSCmdlet.ParameterSetName)) par $env:USERNAME sur $env:COMPUTERNAME ==="

$resultats = @()

if ($PSCmdlet.ParameterSetName -eq 'Csv') {
    $employes = Import-Csv -Path $CheminCsv -Delimiter ';' -Encoding UTF8
    Write-Journal -Message "Fichier « $CheminCsv » : $(@($employes).Count) employé(s) à traiter."

    foreach ($employe in $employes) {
        if ([string]::IsNullOrWhiteSpace($employe.Prenom) -or [string]::IsNullOrWhiteSpace($employe.Nom)) {
            Write-Journal -Niveau AVERTISSEMENT -Message "Ligne incomplète ignorée (Prenom ou Nom vide)."
            continue
        }
        $desc = if ($employe.Description) { $employe.Description.Trim() } else { '' }
        if ($desc.Length -gt 48) { $desc = $desc.Substring(0, 48) }

        $resultats += New-CompteUtilisateur -Prenom $employe.Prenom.Trim() -Nom $employe.Nom.Trim() `
                                            -Groupe $employe.Groupe -Description $desc
    }
}
else {
    $resultats += New-CompteUtilisateur -Prenom $Prenom -Nom $Nom -Groupe $Groupe -Description $Description
}

$nbCrees = @($resultats | Where-Object Statut -eq 'Créé').Count
Write-Journal -Message "=== Fin : $nbCrees compte(s) créé(s) sur $($resultats.Count). Journal : $FichierJournal ==="

# Récapitulatif à l'écran (à transmettre de façon sécurisée aux employés, puis effacer la console)
Write-Host ''
Write-Host 'Récapitulatif — les mots de passe temporaires ne sont affichés qu''une seule fois :' -ForegroundColor Cyan
$resultats | Format-Table -AutoSize
