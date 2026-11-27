# Projet 1 — Script PowerShell de création de comptes utilisateurs

> **Cours :** PowerShell — Automatisation et migration de logiciels (158)
> **Classe :** E2 — **Auteur(s) :** [Prénom Nom]
> **Date :** [JJ.MM.AAAA]

---

## 1. Contexte

Chaque semaine, le service RH envoie une liste de nouveaux employés. Jusqu'ici, leurs comptes Windows étaient créés à la main : nom, mot de passe, groupe… une tâche répétitive et source d'erreurs (fautes de frappe, compte oublié dans un groupe, mot de passe trop simple).

**Objectif :** un script PowerShell qui crée ces comptes automatiquement, un par un ou depuis la liste RH au format CSV.

> [!NOTE]
> **Choix du contexte : comptes locaux.** Le script utilise les cmdlets du module `Microsoft.PowerShell.LocalAccounts` (`New-LocalUser`, etc.). Il se teste sur n'importe quel PC ou VM Windows, sans contrôleur de domaine. Le passage à Active Directory (`New-ADUser`) est décrit au § 9.

---

## 2. Fichiers du projet

| Fichier | Rôle |
|---|---|
| `New-ComptesUtilisateurs.ps1` | Script principal de création des comptes |
| `nouveaux-employes.csv` | Exemple de liste RH (3 employés) |
| `Test-CreationComptes.ps1` | Script de test : crée les comptes de test et affiche les preuves |
| `docs/Projet1-Presentation.pptx` | Support de la soutenance |
| `docs/captures/` | Captures des tests |
| `logs\creation-comptes_AAAA-MM-JJ.log` | Journal créé à chaque exécution (non versionné) |

---

## 3. Cmdlets utilisées

| Cmdlet / commande | Utilité dans le script |
|---|---|
| `New-LocalUser` | Crée le compte local (nom, nom complet, mot de passe, description) |
| `Get-LocalUser` | Vérifie si le compte existe déjà / preuve de création |
| `Get-LocalGroup` | Retrouve le groupe « Utilisateurs » par son SID |
| `Add-LocalGroupMember` | Ajoute le compte au groupe |
| `Get-LocalGroupMember` | Vérifie l'appartenance au groupe |
| `ConvertTo-SecureString` | Transforme le mot de passe généré en `SecureString` (exigé par `New-LocalUser`) |
| `Import-Csv` | Lit la liste RH |
| `[ADSI]"WinNT://…"` | Force le changement de mot de passe à la 1re connexion (pas d'option pour ça dans `New-LocalUser`) |
| `Add-Content` | Écrit dans le journal |

---

## 4. Fonctionnement

```mermaid
flowchart TD
    A[Prénom + Nom<br/>ou ligne du CSV] --> B[Construire l'identifiant pnom<br/>sans accents, 20 car. max]
    B --> C{Le compte<br/>existe déjà ?}
    C -- Oui --> X[Ignoré + avertissement<br/>dans le journal]
    C -- Non --> D{Le groupe<br/>existe ?}
    D -- Non --> Y[Refusé + erreur<br/>dans le journal]
    D -- Oui --> E[Générer un mot de passe<br/>temporaire de 14 caractères]
    E --> F[New-LocalUser]
    F --> G[Forcer le changement<br/>à la 1re connexion]
    G --> H[Add-LocalGroupMember]
    H --> I[Journal + récapitulatif<br/>à l'écran]
```

### Règles appliquées

- **Identifiant au format `pnom`** : initiale du prénom + nom, en minuscules, sans accents, espaces ni tirets, 20 caractères maximum (limite Windows pour un compte local).

  | Employé | Identifiant |
  |---|---|
  | Jean Dupont | `jdupont` |
  | Zoé Béguin | `zbeguin` |
  | Anne-Sophie Favre | `afavre` |
  | François De la Fontaine | `fdelafontaine` |

- **Mot de passe temporaire** : 14 caractères aléatoires, avec au moins une majuscule, une minuscule, un chiffre et un caractère spécial. Les caractères faciles à confondre (`0`/`O`, `1`/`l`/`I`) sont exclus. Il est généré avec un générateur cryptographique (`RNGCryptoServiceProvider`), pas avec `Get-Random`.
- **Changement obligatoire** du mot de passe à la première connexion.
- **Groupe par défaut : « Utilisateurs »**, retrouvé par son SID `S-1-5-32-545`. Le script marche donc sur un Windows en français (« Utilisateurs ») comme en anglais (« Users »).
- **Pas de doublon** : si le compte existe déjà, il est ignoré, rien n'est modifié.
- **Le groupe est vérifié avant la création** : pas de compte créé à moitié si le groupe est mal orthographié.
- **Le mot de passe n'est jamais écrit dans le journal.** Il est affiché une seule fois dans le récapitulatif final.

---

## 5. Prérequis

- Windows 10/11 ou Windows Server 2016+ (module `Microsoft.PowerShell.LocalAccounts` inclus).
- **Windows PowerShell 5.1** (`powershell.exe`). Le script s'arrête avec un message clair s'il est lancé dans PowerShell 7 (`pwsh.exe`), où ce module n'est pas pris en charge nativement.
- Console **lancée en administrateur** (le script le vérifie avec `#Requires -RunAsAdministrator`).
- Autoriser l'exécution du script pour la session en cours :

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

> [!WARNING]
> `-Scope Process` ne modifie la stratégie que pour la fenêtre PowerShell ouverte. Elle revient à la normale à la fermeture.

---

## 6. Utilisation

### 6.1 Paramètres

| Paramètre | Obligatoire | Mode | Description |
|---|---|---|---|
| `-Prenom` | Oui | Unitaire | Prénom de l'employé |
| `-Nom` | Oui | Unitaire | Nom de l'employé |
| `-Groupe` | Non | Unitaire | Groupe local existant. Par défaut : « Utilisateurs » |
| `-Description` | Non | Unitaire | Texte libre (ex. le service), 48 caractères max |
| `-CheminCsv` | Oui | CSV | Chemin de la liste RH |
| `-DossierJournal` | Non | Les deux | Dossier du journal. Par défaut : `logs\` à côté du script |

Les deux modes ne se mélangent pas : soit `-Prenom` / `-Nom`, soit `-CheminCsv`.

L'aide intégrée est disponible avec :

```powershell
Get-Help .\New-ComptesUtilisateurs.ps1 -Full
```

### 6.2 Créer un compte

```powershell
.\New-ComptesUtilisateurs.ps1 -Prenom "Jean" -Nom "Dupont" -Description "Service RH"
```

### 6.3 Créer un compte dans un autre groupe

```powershell
.\New-ComptesUtilisateurs.ps1 -Prenom "Marc" -Nom "Keller" -Groupe "Utilisateurs du Bureau à distance"
```

### 6.4 Créer les comptes de la liste RH

```powershell
.\New-ComptesUtilisateurs.ps1 -CheminCsv .\nouveaux-employes.csv
```

**Format du CSV** (séparateur `;`, encodage UTF-8, comme l'enregistre Excel en « CSV UTF-8 ») :

```csv
Prenom;Nom;Description;Groupe
Luca;Rossi;Service Comptabilité;
Anne-Sophie;Favre;Service Marketing;
François;De la Fontaine;Service Informatique;
```

- `Prenom` et `Nom` sont obligatoires. Une ligne où l'un des deux manque est ignorée.
- `Description` et `Groupe` sont facultatifs. Si `Groupe` est vide, le compte va dans « Utilisateurs ».

### 6.5 Résultat affiché

```text
2026-11-26 11:15:02 [INFO] === Début de l'exécution (mode Csv) par admin sur PC-E2 ===
2026-11-26 11:15:02 [INFO] Fichier « .\nouveaux-employes.csv » : 3 employé(s) à traiter.
2026-11-26 11:15:02 [OK] Compte « lrossi » (Luca Rossi) créé.
...
Récapitulatif — les mots de passe temporaires ne sont affichés qu'une seule fois :

Identifiant   NomComplet              Groupe       MotDePasseTemporaire Statut
-----------   ----------              ------       -------------------- ------
lrossi        Luca Rossi              Utilisateurs Xk7#mQp2…            Créé
```

> [!CAUTION]
> Les mots de passe temporaires s'affichent **une seule fois**. Transmets-les aux employés par un canal sûr (en main propre, pas par e-mail en clair), puis ferme la console ou tape `Clear-Host`.

---

## 7. Tests et validation

Le script `Test-CreationComptes.ps1` lance tous les tests à la suite puis affiche les preuves :

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\Test-CreationComptes.ps1
```

| # | Test | Résultat attendu | Résultat obtenu |
|---|---|---|---|
| 1 | Création unitaire : Jean Dupont | Compte `jdupont` créé, dans « Utilisateurs » | ☐ |
| 2 | Création avec accents : Zoé Béguin | Compte `zbeguin` créé (accents retirés) | ☐ |
| 3 | Import CSV (3 employés) | `lrossi`, `afavre`, `fdelafontaine` créés | ☐ |
| 4 | Doublon : Jean Dupont relancé | « existe déjà : ignoré », rien modifié | ☐ |
| 5 | Groupe inexistant | « groupe introuvable », aucun compte créé | ☐ |
| 6 | Changement de mot de passe forcé | `net user jdupont` : « Le mot de passe doit être changé » = Oui | ☐ |
| 7 | Connexion avec `jdupont` | Windows demande un nouveau mot de passe | ☐ |

### 7.1 Preuve — `Get-LocalUser`

```powershell
Get-LocalUser -Name jdupont, zbeguin, lrossi, afavre, fdelafontaine |
    Format-Table Name, FullName, Enabled, Description, PasswordLastSet
```

![Capture Get-LocalUser](docs/captures/get-localuser.png)

### 7.2 Preuve — appartenance au groupe

```powershell
Get-LocalGroupMember -SID S-1-5-32-545
```

![Capture Get-LocalGroupMember](docs/captures/groupe-utilisateurs.png)

### 7.3 Preuve — changement de mot de passe forcé

```powershell
net user jdupont
```

![Capture net user](docs/captures/net-user.png)

### 7.4 Preuve — journal

![Capture du journal](docs/captures/journal.png)

### 7.5 Nettoyage après les tests

```powershell
Remove-LocalUser -Name jdupont, zbeguin, lrossi, afavre, fdelafontaine
```

---

## 8. Dépannage

| Message | Cause | Solution |
|---|---|---|
| `…cannot be loaded because running scripts is disabled…` | Stratégie d'exécution | `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` |
| `The script … cannot be run because it contains a "#requires" statement for running as Administrator` | Console non admin | Clic droit sur Windows PowerShell → **Exécuter en tant qu'administrateur** |
| « Ce script doit être lancé avec Windows PowerShell 5.1 » | Lancé dans `pwsh` (PowerShell 7) | Ouvrir **Windows PowerShell** (`powershell.exe`) |
| `The password does not meet the password policy requirements` | Stratégie de mot de passe plus stricte que 14 caractères | Augmenter `$Longueur` dans `New-MotDePasseTemporaire` |
| Accents mal affichés (`Ã©`) | CSV pas en UTF-8 | Dans Excel : Enregistrer sous → **CSV UTF-8 (délimité par des virgules)**, puis vérifier que le séparateur est `;` |
| « existe déjà : ignoré » pour deux personnes différentes | Homonymes (ex. Jean et Julie Dupont → `jdupont`) | Créer le 2e compte à la main avec un identifiant différent (`jdupont2`) |

---

## 9. Évolution possible : Active Directory

Dans un domaine, la même logique se transpose au module `ActiveDirectory` (RSAT) :

| Local | Active Directory |
|---|---|
| `New-LocalUser` | `New-ADUser -SamAccountName … -UserPrincipalName … -AccountPassword … -ChangePasswordAtLogon $true -Enabled $true -Path "OU=…"` |
| `Add-LocalGroupMember` | `Add-ADGroupMember` |
| `Get-LocalUser` | `Get-ADUser` |
| ADSI pour forcer le changement | Directement `-ChangePasswordAtLogon $true` |

On pourrait aussi ranger les comptes dans une OU par service à partir de la colonne `Description` du CSV.

---

## 10. Ressources

- [Microsoft Learn — Vue d'ensemble de PowerShell](https://learn.microsoft.com/fr-fr/powershell/scripting/overview)
- [Microsoft Learn — New-LocalUser](https://learn.microsoft.com/fr-fr/powershell/module/microsoft.powershell.localaccounts/new-localuser)
- [Microsoft Learn — Add-LocalGroupMember](https://learn.microsoft.com/fr-fr/powershell/module/microsoft.powershell.localaccounts/add-localgroupmember)
- [Microsoft Learn — Import-Csv](https://learn.microsoft.com/fr-fr/powershell/module/microsoft.powershell.utility/import-csv)
- [Microsoft Learn — SID connus (S-1-5-32-545)](https://learn.microsoft.com/fr-fr/windows-server/identity/ad-ds/manage/understand-security-identifiers)
