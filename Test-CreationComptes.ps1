<#
.SYNOPSIS
    Script de test du Projet 1 : crée 2 comptes en mode unitaire + 3 comptes depuis le CSV,
    puis affiche les preuves à capturer (Get-LocalUser, membres du groupe, net user, journal).

.NOTES
    À lancer dans Windows PowerShell 5.1 ouvert en administrateur, depuis le dossier du projet :
        Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
        .\Test-CreationComptes.ps1
#>

#Requires -RunAsAdministrator

$script = Join-Path $PSScriptRoot 'New-ComptesUtilisateurs.ps1'
$csv    = Join-Path $PSScriptRoot 'nouveaux-employes.csv'
$comptesTest = 'jdupont', 'zbeguin', 'lrossi', 'afavre', 'fdelafontaine'

function Write-Titre([string]$Texte) {
    Write-Host ''
    Write-Host ('=' * 70) -ForegroundColor Cyan
    Write-Host " $Texte" -ForegroundColor Cyan
    Write-Host ('=' * 70) -ForegroundColor Cyan
}

Write-Titre 'TEST 1 — Création unitaire : Jean Dupont'
& $script -Prenom 'Jean' -Nom 'Dupont' -Description 'Service RH'

Write-Titre 'TEST 2 — Création unitaire avec accents : Zoé Béguin'
& $script -Prenom 'Zoé' -Nom 'Béguin' -Description 'Service RH'

Write-Titre 'TEST 3 — Import de la liste RH (CSV, 3 employés)'
& $script -CheminCsv $csv

Write-Titre 'TEST 4 — Doublon : relancer Jean Dupont doit être ignoré'
& $script -Prenom 'Jean' -Nom 'Dupont'

Write-Titre 'TEST 5 — Groupe inexistant : doit être refusé'
& $script -Prenom 'Test' -Nom 'Groupe' -Groupe 'GroupeQuiNExistePas'

Write-Titre 'PREUVE 1 — Get-LocalUser'
Get-LocalUser -Name $comptesTest -ErrorAction SilentlyContinue |
    Format-Table Name, FullName, Enabled, Description, PasswordLastSet -AutoSize

Write-Titre 'PREUVE 2 — Membres du groupe Utilisateurs'
Get-LocalGroupMember -SID 'S-1-5-32-545' |
    Where-Object { $comptesTest -contains ($_.Name -split '\\')[-1] } |
    Format-Table Name, ObjectClass, PrincipalSource -AutoSize

Write-Titre 'PREUVE 3 — Changement de mot de passe forcé (net user jdupont)'
net user jdupont

Write-Titre 'PREUVE 4 — Contenu du journal'
Get-Content -Path (Join-Path $PSScriptRoot 'logs\*.log') -Encoding UTF8 | Select-Object -Last 30

Write-Host ''
Write-Host 'Pour supprimer les comptes de test :' -ForegroundColor Yellow
Write-Host "  Remove-LocalUser -Name $($comptesTest -join ', ')" -ForegroundColor Yellow
