# =====================================================================
# VerifierConfirmation.ps1
# Verification automatique des confirmations de commande fournisseurs
# Lance de maniere asynchrone depuis Outlook VBA (Shell, sans attente)
# -- Outlook ne gele jamais, tout le travail se fait ici, en dehors
# de son fil d'execution.
#
# Utilisation:
#   powershell -ExecutionPolicy Bypass -File VerifierConfirmation.ps1 -EntryID "..." -StoreID "..."
#   powershell -ExecutionPolicy Bypass -File VerifierConfirmation.ps1 -Interactive
#   powershell -ExecutionPolicy Bypass -File VerifierConfirmation.ps1 -EntryID "..." -StoreID "..." -Force
# =====================================================================

param(
    [string]$EntryID = "",
    [string]$StoreID = "",
    [switch]$Force,
    [switch]$Interactive,
    [switch]$Audit,
    [int]$Nombre = 50
)

Add-Type -AssemblyName System.Windows.Forms

# =====================================================================
# MISE A JOUR AUTOMATIQUE depuis GitHub
# Verifie a chaque lancement si une version plus recente du script existe.
# Si oui: remplace ce fichier, relance avec les memes parametres, sort.
# En cas d'echec (pas de connexion, repo indisponible): continue
# normalement avec la version locale -- jamais bloquant.
# =====================================================================

$GitHubRawUrl = "https://raw.githubusercontent.com/dantibo1978-png/gromec-outlook-automation/main/VerifierConfirmation.ps1"

function Update-ScriptSiNecessaire {
    try {
        # Telechargement force en UTF-8 explicite (plutot que de se fier a
        # l'en-tete de reponse GitHub, qui peut etre ambigu) pour eviter toute
        # corruption des caracteres accentues avant meme la comparaison.
        $webClient = New-Object System.Net.WebClient
        $webClient.Encoding = [System.Text.Encoding]::UTF8
        $remoteContent = $webClient.DownloadString($GitHubRawUrl)
        $webClient.Dispose()
    } catch {
        return  # Pas de connexion ou GitHub indisponible -- on continue avec la version locale
    }

    if ([string]::IsNullOrWhiteSpace($remoteContent)) { return }

    $scriptPath = $PSCommandPath
    if ([string]::IsNullOrEmpty($scriptPath)) { return }  # Securite si lance autrement qu'en fichier

    try {
        $localContent = Get-Content -Path $scriptPath -Raw -Encoding UTF8
    } catch {
        return
    }

    # Normaliser les fins de ligne avant comparaison (evite les faux positifs)
    $normLocal  = ($localContent  -replace "`r`n", "`n").Trim()
    $normRemote = ($remoteContent -replace "`r`n", "`n").Trim()

    if ($normLocal -eq $normRemote) { return }  # Deja a jour

    try {
        # Ecriture en UTF-8 AVEC BOM explicite et unique (System.Text.Encoding::UTF8
        # genere toujours un seul BOM correct) -- evite le bug de double-BOM possible
        # avec Set-Content -Encoding UTF8 sur PowerShell 5.1.
        $utf8AvecBom = New-Object System.Text.UTF8Encoding($true)
        [System.IO.File]::WriteAllText($scriptPath, $remoteContent, $utf8AvecBom)
    } catch {
        return  # Fichier verrouille ou inaccessible en ecriture -- continuer avec version locale
    }

    # Relancer avec les memes parametres que cet appel
    $argList = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $scriptPath)
    if ($EntryID -ne "")  { $argList += @("-EntryID", $EntryID) }
    if ($StoreID -ne "")  { $argList += @("-StoreID", $StoreID) }
    if ($Force)           { $argList += "-Force" }
    if ($Interactive)     { $argList += "-Interactive" }
    if ($Audit)           { $argList += "-Audit" }
    if ($Nombre -ne 50)   { $argList += @("-Nombre", $Nombre) }

    Start-Process -FilePath "powershell.exe" -ArgumentList $argList -WindowStyle Hidden
    exit 0
}

Update-ScriptSiNecessaire

# --- Une seule instance a la fois (les autres attendent leur tour) ---
$Script:MutexVC = New-Object System.Threading.Mutex($false, "Global\GromecVerifierConfirmation")
$acquis = $Script:MutexVC.WaitOne(120000)  # attendre max 2 min
if (-not $acquis) {
    exit 0
}

# --- Chemin du dossier de donnees (meme que la version VBA) ---
$DataFolder = "U:\GromecOutlook\"
$ConfigPath = Join-Path $DataFolder "config.json"

if (-not (Test-Path $ConfigPath)) {
    [System.Windows.Forms.MessageBox]::Show("Fichier config.json introuvable dans $DataFolder", "Erreur de configuration", "OK", "Error") | Out-Null
    exit 1
}

$Config = Get-Content $ConfigPath -Raw | ConvertFrom-Json

# Supporte ClaudeApiKey en clair OU ClaudeApiKeyEncrypted (DPAPI)
if ($Config.ClaudeApiKeyEncrypted) {
    try {
        Add-Type -AssemblyName System.Security
        $bytes = [Convert]::FromBase64String($Config.ClaudeApiKeyEncrypted)
        $decrypted = [System.Security.Cryptography.ProtectedData]::Unprotect($bytes, $null, [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
        $ClaudeApiKey = [System.Text.Encoding]::UTF8.GetString($decrypted)
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Impossible de dechiffrer ClaudeApiKeyEncrypted : $($_.Exception.Message)", "Erreur", "OK", "Error") | Out-Null
        exit 1
    }
} else {
    $ClaudeApiKey = $Config.ClaudeApiKey
}

# Migration auto : si la cle est encore en clair, la chiffrer et supprimer l'ancienne
if ($Config.ClaudeApiKey -and -not $Config.ClaudeApiKeyEncrypted) {
    try {
        Add-Type -AssemblyName System.Security
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Config.ClaudeApiKey)
        $encrypted = [System.Security.Cryptography.ProtectedData]::Protect($bytes, $null, [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
        $b64 = [Convert]::ToBase64String($encrypted)
        $Config | Add-Member -NotePropertyName "ClaudeApiKeyEncrypted" -NotePropertyValue $b64 -Force
        $Config.PSObject.Properties.Remove("ClaudeApiKey")
        $Config | ConvertTo-Json -Depth 5 | Set-Content $ConfigPath -Encoding UTF8
    } catch {}
}
$ClaudeModel    = $Config.ClaudeModel
$ClaudeApiUrl   = $Config.ClaudeApiUrl
$FirebaseUrl    = $Config.FirebaseUrl
$FirebaseSecret = if ($Config.firebase_secret) { [string]$Config.firebase_secret } else { "" }
$JoursRecherche = $Config.JoursRechercheEnvoyes
$SeuilConfiance = $Config.SeuilConfiance

function Invoke-Firebase {
    param([string]$Uri, [string]$Method = 'Get', [string]$Body, [string]$ContentType, [int]$TimeoutSec = 15)
    if ($FirebaseSecret) {
        $sep = if ($Uri -match '\?') { '&' } else { '?' }
        $Uri = "${Uri}${sep}auth=$FirebaseSecret"
    }
    $params = @{ Uri = $Uri; Method = $Method; TimeoutSec = $TimeoutSec }
    if ($Body) { $params.Body = $Body }
    if ($ContentType) { $params.ContentType = $ContentType }
    Invoke-RestMethod @params
}

# Synchroniser le toggle avec le statut de reponse automatique Outlook (Out of Office)
# Utilise un flag "pause_oof" pour distinguer une pause OOF d'une pause manuelle
if (-not $Force.IsPresent) {
    try {
        $outlookOOF = New-Object -ComObject Outlook.Application
        $nsOOF = $outlookOOF.GetNamespace("MAPI")
        $storeOOF = $nsOOF.DefaultStore
        $oofActif = $storeOOF.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x661D000B")
        if ($oofActif -eq $true) {
            try {
                $valActuelToggle = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/valeurs/programme_actif.json" -TimeoutSec 5
                if ($valActuelToggle -ne $false) {
                    Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/valeurs.json" -Method Patch -ContentType "application/json" -Body '{"programme_actif":false,"pause_oof":true}' -TimeoutSec 5 | Out-Null
                    Write-Log "INFO  Reponse automatique Outlook detectee -- programme mis en pause automatiquement"
                }
            } catch {}
            exit 0
        } else {
            try {
                $pauseOOF = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/valeurs/pause_oof.json" -TimeoutSec 5
                if ($pauseOOF -eq $true) {
                    Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/valeurs.json" -Method Patch -ContentType "application/json" -Body '{"programme_actif":true,"pause_oof":false}' -TimeoutSec 5 | Out-Null
                    Write-Log "INFO  Reponse automatique Outlook desactivee -- programme reactive automatiquement"
                }
            } catch {}
        }
    } catch {}
}

# Verifier si le programme est en pause (sauf reclassification manuelle -Force)
if (-not $Force.IsPresent) {
    try {
        $valActif = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/valeurs/programme_actif.json" -TimeoutSec 5
        if ($valActif -eq $false) { exit 0 }
    } catch {}
}

$FichierFournisseurs  = Join-Path $DataFolder "fournisseurs_appris.csv"
$FichierConversations = Join-Path $DataFolder "conversations_traitees.csv"
$FichierJournal       = Join-Path $DataFolder "journal_confirmations.csv"
$FichierRapportExcel  = Join-Path $DataFolder "Rapport_Confirmations.xlsx"
$FichierComportementCorps = Join-Path $DataFolder "comportement_corps.csv"
$DossierCachePO = Join-Path $DataFolder "cache_po"
if (-not (Test-Path $DossierCachePO)) { New-Item -ItemType Directory -Path $DossierCachePO -Force | Out-Null }

# ── Configuration SAP DI API ─────────────────────────────────────────────────
$Script:SAP_Server     = "NDB@hana:30013"
$Script:SAP_DbType     = 9  # dst_HANADB
$Script:SAP_UseTrusted = $false
$Script:SAP_User       = ""
$Script:SAP_Password   = ""
$Script:SAP_DB_Prod    = "SAP_GROMEC_PROD"
try {
    if ($Config.sap_user)     { $Script:SAP_User     = [string]$Config.sap_user }
    if ($Config.sap_password) { $Script:SAP_Password = [string]$Config.sap_password }
    if ($Config.sap_db_prod)  { $Script:SAP_DB_Prod  = [string]$Config.sap_db_prod }
} catch {}
$Script:SAP_DB = $Script:SAP_DB_Prod
# ──────────────────────────────────────────────────────────────────────────────

# Nombre de confirmations identiques consecutives (par adresse exacte) avant que
# le script applique automatiquement "verifier le corps" sans repasser par le
# dialogue manuel. Une reponse contraire remet le compteur du cote oppose a zero
# (voir Set-ReponseCorps).
$SeuilConfianceCorps = 5

# Exclusions de sujets chargees depuis Firebase (gromec_vba/parametres/sujets_exclus)
$Script:SujetsExclus = @()
try {
    $repSujets = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/sujets_exclus.json" -TimeoutSec 10
    if ($repSujets -and $repSujets.PSObject.Properties.Count -gt 0) {
        $Script:SujetsExclus = @($repSujets.PSObject.Properties | ForEach-Object {
            if ($_.Value.texte) { $_.Value.texte } else { [string]$_.Value }
        })
    }
} catch {}

# Exclusions de domaines chargees depuis Firebase (gromec_vba/parametres/domaines_exclus)
$Script:DomainesExclusFB = @()
try {
    $repDomaines = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/domaines_exclus.json" -TimeoutSec 10
    if ($repDomaines -and $repDomaines.PSObject.Properties.Count -gt 0) {
        $Script:DomainesExclusFB = @($repDomaines.PSObject.Properties | ForEach-Object {
            if ($_.Value.domaine) { $_.Value.domaine } else { [string]$_.Value }
        }) | ForEach-Object { $_.ToLower().Trim() }
    }
} catch {}

# Parametres configurables charges depuis Firebase (gromec_vba/parametres/valeurs)
$Script:ParamTolerancePrix   = 0.015
$Script:ParamSeuilConfiance  = 0.85
try {
    $repValeurs = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/valeurs.json" -TimeoutSec 10
    if ($repValeurs) {
        if ($repValeurs.tolerance_prix)        { $Script:ParamTolerancePrix  = [double]$repValeurs.tolerance_prix }
        if ($repValeurs.seuil_confiance_auto)   { $Script:ParamSeuilConfiance = [double]$repValeurs.seuil_confiance_auto / 100.0 }
    }
} catch {}

# Alias de domaines: fournisseurs qui repondent d'un domaine different de celui
# ou on a envoye la commande (ex: envoye a @nimatec.com, reponse de @boshart.com).
# Firebase: gromec_vba/parametres/domaines_alias = { "nimatec.com": "boshart.com", ... }
# Bidirectionnel: chaque paire est stockee dans les deux sens.
$Script:DomainesAlias = @{}
try {
    $repAlias = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/parametres/domaines_alias.json" -TimeoutSec 10
    if ($repAlias -and $repAlias.PSObject.Properties.Count -gt 0) {
        foreach ($prop in $repAlias.PSObject.Properties) {
            $k = $prop.Name.ToLower().Trim()
            $v = ([string]$prop.Value).ToLower().Trim()
            if (-not $Script:DomainesAlias.ContainsKey($k)) { $Script:DomainesAlias[$k] = @() }
            $Script:DomainesAlias[$k] += $v
            if (-not $Script:DomainesAlias.ContainsKey($v)) { $Script:DomainesAlias[$v] = @() }
            $Script:DomainesAlias[$v] += $k
        }
    }
} catch {}

# =====================================================================
# FONCTIONS - Firebase
# =====================================================================

function Write-Log {
    param([string]$Message)
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    Write-Host "[$ts] $Message"
    try {
        $niveau = if ($Message -like "ERREUR*") { "erreur" } elseif ($Message -like "WARN*") { "warn" } else { "info" }
        $body = @{ ts = $ts; msg = $Message; niveau = $niveau; source = "Verifier" } | ConvertTo-Json -Compress
        Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/logs.json" -Method Post -Body $body -ContentType "application/json" -TimeoutSec 3 | Out-Null
    } catch {}
}

# =====================================================================
# MODE AUDIT (-Audit) -- trace pas-a-pas des decisions (classification,
# recherche du courriel envoye, extractions PDF) pour diagnostiquer un
# courriel precis (ex: fournisseurs problematiques comme Masco).
# Ecrit UNIQUEMENT dans un fichier local -- jamais vers Firebase, pour ne
# pas reproduire le probleme de quota de bande passante deja rencontre.
# =====================================================================
$Script:AuditMode = $false
$Script:AuditLignes = New-Object System.Collections.Generic.List[string]

function Write-Audit {
    param([string]$Section, [string]$Contenu)
    if (-not $Script:AuditMode) { return }
    $ts = (Get-Date).ToString("HH:mm:ss")
    $bloc = "`n===== [$ts] $Section =====`n$Contenu"
    $Script:AuditLignes.Add($bloc)
    Write-Host $bloc -ForegroundColor Cyan
}

function Save-AuditTrace {
    param([string]$Identifiant)
    if (-not $Script:AuditMode -or $Script:AuditLignes.Count -eq 0) { return }
    try {
        $dossierAudit = "U:\GromecOutlook\audit"
        if (-not (Test-Path $dossierAudit)) { New-Item -ItemType Directory -Path $dossierAudit -Force | Out-Null }
        $nomFichier = "audit_$($Identifiant)_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
        $chemin = Join-Path $dossierAudit $nomFichier
        ($Script:AuditLignes -join "`n") | Set-Content -Path $chemin -Encoding UTF8
        Write-Host "`n[AUDIT] Trace complete enregistree dans : $chemin" -ForegroundColor Green
    } catch {
        Write-Host "[AUDIT] Erreur d'ecriture du fichier de trace : $($_.Exception.Message)" -ForegroundColor Red
    }
}

function Get-FirebaseValue {
    param([string]$Chemin)
    try {
        $url = "$FirebaseUrl$Chemin.json"
        $rep = Invoke-Firebase -Uri $url -TimeoutSec 15
        return $rep
    } catch {
        return $null
    }
}

function Invoke-AvecRetry {
    # Reessaie une action Firebase (ecriture) jusqu'a 3 fois avec backoff exponentiel,
    # meme pattern que Invoke-ClaudeMessage/Invoke-ClaudeDocument. Utilise pour les
    # ecritures dont la perte silencieuse fait perdre un resultat de comparaison
    # complet (contrairement aux simples mises a jour de statut, moins critiques).
    param([scriptblock]$Action)
    $delai = 2
    for ($tentative = 1; $tentative -le 3; $tentative++) {
        try {
            return (& $Action)
        } catch {
            if ($tentative -eq 3) { throw }
            Start-Sleep -Seconds $delai
            $delai *= 2
        }
    }
}

function Set-FirebaseValue {
    param([string]$Chemin, [string]$Valeur)
    try {
        $url = "$FirebaseUrl$Chemin.json"
        $jsonBody = $Valeur | ConvertTo-Json -Compress
        Invoke-Firebase -Uri $url -Method Put -Body $jsonBody -ContentType "application/json; charset=utf-8" -TimeoutSec 15 | Out-Null
        return $true
    } catch {
        return $false
    }
}

function Write-FirebaseHistorique {
    param([string]$Fournisseur, [string]$Sujet, [string]$StatutGlobal, $Resultats, [string]$Devise, [string]$NumeroCommande, [string]$EntryID = "", [string]$StoreID = "", [string]$HistoriqueId = "", $Entete = $null, [string]$ModeAnalyse = "", [datetime]$DateReception = [datetime]::MinValue)

    if ($Resultats.Count -eq 0) { return }

    $articles = @()
    foreach ($r in $Resultats) {
        $articles += @{
            sapLigne   = $r.SapLineNbr
            sapArticle = $r.SapArticle
            sapCode    = $r.SapCodeManuf
            sapDesc    = $r.SapDesc
            sapQty     = $r.SapQty
            sapPrix    = $r.SapPrice
            pdfCode    = $r.PdfCode
            pdfQty     = $r.PdfQty
            pdfPrix    = $r.PdfUnit
            diffQty    = $r.DiffQty
            diffUnit   = $r.DiffUnit
            diffTotal  = $r.DiffTotal
            statut     = $r.Statut
            methode    = $r.Methode
            confiance  = $r.Confiance
        }
    }

    $nbEcarts = ($Resultats | Where-Object { $_.Statut -eq "ECART" }).Count
    $nbNonTrouves = ($Resultats | Where-Object { $_.Statut -eq "NON_TROUVE" }).Count

    $dateAffichee = if ($DateReception -ne [datetime]::MinValue) { $DateReception.ToString("yyyy-MM-ddTHH:mm:ss") } else { (Get-Date -Format "yyyy-MM-ddTHH:mm:ss") }
    $entree = @{
        date         = $dateAffichee
        fournisseur  = $Fournisseur
        sujet        = $Sujet
        statut       = $StatutGlobal
        devise       = $Devise
        numeroCommande = $NumeroCommande
        nbEcarts     = $nbEcarts
        nbNonTrouves = $nbNonTrouves
        articles     = $articles
        entryID      = $EntryID
        storeID      = $StoreID
        resolu       = $false
        syncedResolu = $false
        poReviseRequis = [bool]$Script:PoReviseRequis
        actionRequise = $true
    }
    if ($ModeAnalyse -ne "") { $entree["modeAnalyse"] = $ModeAnalyse }
    if ($null -ne $Entete) { $entree["entete"] = $Entete }

    try {
        # Chercher une entree existante par entryID pour eviter les doublons
        # lors des reclassifications (le meme courriel re-traite doit remplacer
        # l'ancienne carte, pas en creer une nouvelle).
        if ($HistoriqueId -eq "" -and $EntryID -ne "") {
            try {
                $existant = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/historique.json?orderBy=%22entryID%22&equalTo=%22$EntryID%22" -TimeoutSec 10
                if ($null -ne $existant -and $existant.PSObject.Properties.Count -gt 0) {
                    $HistoriqueId = $existant.PSObject.Properties.Name | Select-Object -First 1
                }
            } catch {}
        }

        if ($HistoriqueId -ne "") {
            # PATCH (pas PUT) : un PUT remplacerait le noeud au complet et effacerait
            # les champs geres par SyncDTW.ps1 (syncSAP, confirme, dtw_statut, ...)
            # qui ne font pas partie de $entree, causant un re-import DTW d'un BC
            # deja synchronise avec SAP si le courriel est retraite entre-temps.
            $url = "${FirebaseUrl}gromec_vba/historique/$HistoriqueId.json"
            $jsonBody = $entree | ConvertTo-Json -Depth 10 -Compress
            Invoke-AvecRetry -Action { Invoke-Firebase -Uri $url -Method Patch -Body $jsonBody -ContentType "application/json; charset=utf-8" -TimeoutSec 15 } | Out-Null
        } else {
            $url = "${FirebaseUrl}gromec_vba/historique.json"
            $jsonBody = $entree | ConvertTo-Json -Depth 10 -Compress
            Invoke-AvecRetry -Action { Invoke-Firebase -Uri $url -Method Post -Body $jsonBody -ContentType "application/json; charset=utf-8" -TimeoutSec 15 } | Out-Null
        }
    } catch {
        # Echec silencieux -- le rapport Excel local reste la source de verite principale
    }
}

function Update-FirebaseChamp {
    param([string]$Chemin, [hashtable]$Champs)
    try {
        $url = "$FirebaseUrl$Chemin.json"
        $jsonBody = $Champs | ConvertTo-Json -Compress
        Invoke-Firebase -Uri $url -Method Patch -Body $jsonBody -ContentType "application/json; charset=utf-8" -TimeoutSec 15 | Out-Null
        return $true
    } catch {
        return $false
    }
}

function Sync-ResolusVersOutlook {
    param($Namespace, $Historique)

    if ($null -eq $Historique) { return }
    $historique = $Historique

    foreach ($cle in $historique.PSObject.Properties.Name) {
        $entree = $historique.$cle

        $resolu = [bool]$entree.resolu
        $syncedResolu = [bool]$entree.syncedResolu

        if ($resolu -eq $syncedResolu) { continue }  # Deja synchronise, rien a faire

        $entryID = $entree.entryID
        $storeID = $entree.storeID
        if ([string]::IsNullOrEmpty($entryID)) { continue }  # Ancienne entree sans EntryID -- ignoree

        try {
            $mail = $Namespace.GetItemFromID($entryID, $storeID)
            if ($null -ne $mail) {
                Set-CategorieConfirmation $mail $resolu
            }
            # Marquer comme synchronise, que le courriel ait ete trouve ou non
            # (s'il a ete deplace/supprime, on evite de reessayer indefiniment)
            Update-FirebaseChamp "gromec_vba/historique/$cle" @{ syncedResolu = $resolu } | Out-Null
        } catch {
            # Courriel introuvable ou erreur Outlook -- on marque quand meme synchronise
            # pour eviter une boucle de tentatives infructueuses
            Update-FirebaseChamp "gromec_vba/historique/$cle" @{ syncedResolu = $resolu } | Out-Null
        }
    }
}

function Clear-CategorieConfirmation {
    param($MailItem)
    $catOK = "Confirmation OK"
    $catEcart = "Confirmation - Ecart"
    $catNonTrouve = "Confirmation - Non trouve"
    $cats = $MailItem.Categories
    if ([string]::IsNullOrEmpty($cats)) { return }
    $cats = $cats -replace [regex]::Escape($catOK), "" -replace [regex]::Escape($catEcart), "" -replace [regex]::Escape($catNonTrouve), ""
    $cats = ($cats -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }) -join ", "
    $MailItem.Categories = $cats
    $MailItem.Save()
}

function Sync-SuppressionsVersOutlook {
    param($Namespace)

    # Quand une fiche est effacee du dashboard, index.html pousse une entree
    # dans gromec_vba/categoriesAEffacer avec l'entryID/storeID du courriel
    # concerne -- on retire ici la categorie Outlook (Confirmation OK /
    # Confirmation - Ecart) pour que le code de couleur disparaisse aussi.
    try {
        $suppressions = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/categoriesAEffacer.json" -TimeoutSec 15
    } catch {
        return
    }
    if ($null -eq $suppressions -or $suppressions -eq "null") { return }

    foreach ($cle in $suppressions.PSObject.Properties.Name) {
        $item = $suppressions.$cle
        $entryID = $item.entryID
        $storeID = $item.storeID

        if (-not [string]::IsNullOrEmpty($entryID)) {
            try {
                $mail = $Namespace.GetItemFromID($entryID, $storeID)
                if ($null -ne $mail) { Clear-CategorieConfirmation $mail }
            } catch {}
        }

        try {
            Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/categoriesAEffacer/$cle.json" -Method Delete -TimeoutSec 10 | Out-Null
        } catch {}
    }
}

function Sync-ReessaisManuels {
    param($Namespace, $Historique)

    if ($null -eq $Historique) { return }
    $historique = $Historique

    foreach ($cle in $historique.PSObject.Properties.Name) {
        $entree = $historique.$cle

        if ([bool]$entree.aReessayer -ne $true) { continue }

        $entryID = $entree.entryID
        $storeID = $entree.storeID
        if ([string]::IsNullOrEmpty($entryID)) { continue }

        try {
            $mail = $Namespace.GetItemFromID($entryID, $storeID)
        } catch {
            $mail = $null
        }

        if ($null -eq $mail) {
            Update-FirebaseChamp "gromec_vba/historique/$cle" @{
                raisonEchec      = "COURRIEL_ORIGINAL_INTROUVABLE"
                aReessayer       = $false
                dateDernierEssai = (Get-Date -Format "yyyy-MM-ddTHH:mm:ss")
            } | Out-Null
            continue
        }

        $numeroBCManuel = $entree.numeroBCManuel
        if ($entree.statut -eq "NON_APPARIE" -and [string]::IsNullOrEmpty($numeroBCManuel)) { continue }

        Write-Log "INFO  Retraitement contestation pour $cle (type: $($entree.contestation.type))"

        if ($entree.contestation.type -eq "pas_confirmation") {
            Set-PrefixeSujet $mail "[Reclass.]"
            Update-FirebaseChamp "gromec_vba/historique/$cle" @{
                statut           = "RECLASSE_IGNORER"
                aReessayer       = $false
                dateDernierEssai = (Get-Date -Format "yyyy-MM-ddTHH:mm:ss")
                reclassification = "Contestation: pas une confirmation"
            } | Out-Null
            Write-Log "INFO  Contestation pas_confirmation : email reclasse IGNORER pour $cle"
            continue
        }

        Invoke-TraiterComparaison $Namespace $mail $numeroBCManuel $cle
    }
}

function Get-DictionnaireFournisseurs {
    $dict = Get-FirebaseValue "gromec_vba/dict_fournisseurs"
    $regles = Get-FirebaseValue "gromec_vba/regles_generales"
    if ([string]::IsNullOrEmpty($dict)) {
        # Fallback minimal si Firebase inaccessible
        $dict = "* ASC: netUnit=colonne NET, qty=QUANTITY+B/O QTY`n* WIKA Instruments: code=colonne Item, qty=QtyUnit avant pcs, netUnit=Unit price`n* Boshart (Confirmation): code=Item Number/Customer PN, qty=Quantity, netUnit=Net Price`n* Goulds Pumps: prix souvent USD -- indiquer USD`n* CCTF: qty UM souvent FT (pieds) mais le prix affiche (Unit Price) est TOUJOURS par tranche de 100 unites quand la colonne Price UM = CFT -- diviser le prix affiche par 100 pour obtenir le prix unitaire net reel (ex: 148.00 CFT -> 1.48/FT, 84.00 CFT -> 0.84/FT)."
        $regles = "- qty = quantite COMMANDEE (colonne Comm./Ord., Qty Ordered, Quantity, etc.) -- ne PAS additionner la colonne AV/BO, Back Order, ou Balance; le back-order represente la portion non disponible de la meme quantite, pas une quantite supplementaire`n- netUnit = prix UNITAIRE net final`n- code = code article du FOURNISSEUR (pas le code SAP Gromec)`n- Si devise USD detectee: ecrire USD, sinon CAD"
    }
    return @{ Dict = $dict; Regles = $regles }
}

function Get-CorrectionsUtilisateur {
    param([string]$NomFournisseur = "")
    try {
        $corrections = Get-FirebaseValue "gromec_vba/corrections"
        if ($null -eq $corrections -or $corrections -is [string]) { return "" }
        $lignes = @()
        foreach ($prop in $corrections.PSObject.Properties) {
            $c = $prop.Value
            if ($NomFournisseur -ne "" -and $c.fournisseur -ne "" -and $c.fournisseur -ne $NomFournisseur) { continue }
            $typeTxt = switch ($c.type) {
                "faux_ok"       { "classe comme CONFORME mais avait des ecarts" }
                "faux_ecart"    { "classe comme ECART mais etait conforme" }
                "mauvais_mode"  { "mauvais mode d'analyse (corps vs PDF)" }
                default         { $c.type }
            }
            $desc = "- Fournisseur '$($c.fournisseur)' BC $($c.numeroBC): $typeTxt"
            if ($c.raison -ne "") { $desc += " -- detail: $($c.raison)" }
            $lignes += $desc
        }
        if ($lignes.Count -eq 0) { return "" }
        $limite = [Math]::Min($lignes.Count, 15)
        return ($lignes[-$limite..-1] -join "`n")
    } catch { return "" }
}

function Add-FournisseurAuDictionnaire {
    param([string]$NouvelleLigne)
    $dictActuel = Get-FirebaseValue "gromec_vba/dict_fournisseurs"
    if ([string]::IsNullOrEmpty($dictActuel)) { return $false }
    $nouveauDict = "$dictActuel`n$NouvelleLigne"
    return (Set-FirebaseValue "gromec_vba/dict_fournisseurs" $nouveauDict)
}

# =====================================================================
# FONCTIONS - API Claude
# =====================================================================

function ConvertTo-Base64File {
    param([string]$Chemin)
    try {
        $bytes = [System.IO.File]::ReadAllBytes($Chemin)
        return [System.Convert]::ToBase64String($bytes)
    } catch {
        return ""
    }
}

function Invoke-ClaudeMessage {
    param([string]$SystemPrompt, [string]$UserPrompt)
    $body = @{
        model      = $ClaudeModel
        max_tokens = 2048
        system     = $SystemPrompt
        messages   = @(@{ role = "user"; content = $UserPrompt })
    } | ConvertTo-Json -Depth 10

    $headers = @{
        "x-api-key"         = $ClaudeApiKey
        "anthropic-version" = "2023-06-01"
    }
    $delai = 2
    for ($tentative = 1; $tentative -le 3; $tentative++) {
        try {
            $rep = Invoke-RestMethod -Uri $ClaudeApiUrl -Method Post -Headers $headers -Body $body -ContentType "application/json; charset=utf-8" -TimeoutSec 90
            $texte = ($rep.content | Where-Object { $_.type -eq "text" } | Select-Object -First 1).text
            return $texte
        } catch {
            if ($tentative -eq 3) { return "ERREUR: $($_.Exception.Message)" }
            Start-Sleep -Seconds $delai
            $delai *= 2
        }
    }
}

function Invoke-ClaudeDocument {
    param([string]$Base64PDF, [string]$TextPrompt)
    $body = @{
        model      = $ClaudeModel
        max_tokens = 16000
        messages   = @(
            @{
                role    = "user"
                content = @(
                    @{
                        type   = "document"
                        source = @{
                            type       = "base64"
                            media_type = "application/pdf"
                            data       = $Base64PDF
                        }
                    },
                    @{
                        type = "text"
                        text = $TextPrompt
                    }
                )
            }
        )
    } | ConvertTo-Json -Depth 10

    $headers = @{
        "x-api-key"         = $ClaudeApiKey
        "anthropic-version" = "2023-06-01"
    }
    $delai = 2
    for ($tentative = 1; $tentative -le 3; $tentative++) {
        try {
            $rep = Invoke-RestMethod -Uri $ClaudeApiUrl -Method Post -Headers $headers -Body $body -ContentType "application/json; charset=utf-8" -TimeoutSec 120
            $texte = ($rep.content | Where-Object { $_.type -eq "text" } | Select-Object -First 1).text
            return $texte
        } catch {
            if ($tentative -eq 3) { return "ERREUR: $($_.Exception.Message)" }
            Start-Sleep -Seconds $delai
            $delai *= 2
        }
    }
}

function Invoke-ClaudeMessageAvecImages {
    <#
    Comme Invoke-ClaudeMessage mais peut inclure des images (captures d'ecran
    de prix collees dans le corps du courriel plutot que du texte, ex: OSB).
    $Images est un tableau de @{ Base64 = "..."; MediaType = "image/png" }.
    #>
    param([string]$TextPrompt, [array]$Images)

    $contenu = @()
    foreach ($img in $Images) {
        $contenu += @{
            type   = "image"
            source = @{ type = "base64"; media_type = $img.MediaType; data = $img.Base64 }
        }
    }
    $contenu += @{ type = "text"; text = $TextPrompt }

    $body = @{
        model      = $ClaudeModel
        max_tokens = 4096
        messages   = @(@{ role = "user"; content = $contenu })
    } | ConvertTo-Json -Depth 10

    $headers = @{
        "x-api-key"         = $ClaudeApiKey
        "anthropic-version" = "2023-06-01"
    }
    $delai = 2
    for ($tentative = 1; $tentative -le 3; $tentative++) {
        try {
            $rep = Invoke-RestMethod -Uri $ClaudeApiUrl -Method Post -Headers $headers -Body $body -ContentType "application/json; charset=utf-8" -TimeoutSec 120
            return ($rep.content | Where-Object { $_.type -eq "text" } | Select-Object -First 1).text
        } catch {
            if ($tentative -eq 3) { return "ERREUR: $($_.Exception.Message)" }
            Start-Sleep -Seconds $delai
            $delai *= 2
        }
    }
}

function Get-ImagesCorpsCourriel {
    <#
    Recupere les images embarquees dans le corps d'un courriel (captures
    d'ecran de prix, souvent collees directement plutot qu'ecrites en texte)
    en excluant les logos/signatures (petits fichiers ou noms evocateurs).
    Retourne max 3 images (les plus grosses) pour limiter le cout API.
    #>
    param($MailItem)

    $candidates = @()
    foreach ($piece in $MailItem.Attachments) {
        $nom = $piece.FileName
        if ($nom -notmatch '\.(png|jpg|jpeg|gif)$') { continue }
        if ($nom -match '(?i)logo|signature|sig[-_]|icon') { continue }
        if ($piece.Size -lt 5000) { continue }
        $candidates += $piece
    }

    $candidates = $candidates | Sort-Object -Property Size -Descending | Select-Object -First 3

    $images = @()
    foreach ($piece in $candidates) {
        try {
            $chemin = Join-Path $env:TEMP "ps_img_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($piece.FileName)"
            $piece.SaveAsFile($chemin)
            $b64 = ConvertTo-Base64File $chemin
            Remove-Item $chemin -Force -ErrorAction SilentlyContinue
            if ([string]::IsNullOrEmpty($b64)) { continue }
            $ext = ([System.IO.Path]::GetExtension($piece.FileName)).TrimStart(".").ToLower()
            $mediaType = if ($ext -eq "jpg") { "image/jpeg" } else { "image/$ext" }
            $images += @{ Base64 = $b64; MediaType = $mediaType }
        } catch {}
    }
    return $images
}

# =====================================================================
# FONCTIONS - Apprentissage (CSV) -- meme format que la version VBA
# =====================================================================

function Get-CompteursFournisseur {
    param([string]$Adresse)
    $nbOui = 0; $nbNon = 0
    if (Test-Path $FichierFournisseurs) {
        foreach ($ligne in Get-Content $FichierFournisseurs) {
            $champs = $ligne -split ","
            if ($champs.Count -ge 3 -and $champs[0].Trim().ToLower() -eq $Adresse.ToLower()) {
                $nbOui = [int]$champs[1]
                $nbNon = [int]$champs[2]
                break
            }
        }
    }
    return @{ Oui = $nbOui; Non = $nbNon }
}

function Get-StatutFournisseurConnu {
    param([string]$Adresse)
    $c = Get-CompteursFournisseur $Adresse
    if ($c.Oui -ge $SeuilConfiance -and $c.Non -eq 0) { return "OUI" }
    if ($c.Non -ge $SeuilConfiance -and $c.Oui -eq 0) { return "NON" }
    return "INCERTAIN"
}

function Set-ReponseFournisseur {
    param([string]$Adresse, [bool]$EstConfirmation)
    $c = Get-CompteursFournisseur $Adresse
    if ($EstConfirmation) { $c.Oui++ } else { $c.Non++ }

    $lignes = @()
    $trouve = $false
    if (Test-Path $FichierFournisseurs) {
        foreach ($ligne in Get-Content $FichierFournisseurs) {
            $champs = $ligne -split ","
            if ($champs.Count -ge 3 -and $champs[0].Trim().ToLower() -eq $Adresse.ToLower()) {
                $lignes += "$Adresse,$($c.Oui),$($c.Non)"
                $trouve = $true
            } else {
                $lignes += $ligne
            }
        }
    }
    if (-not $trouve) { $lignes += "$Adresse,$($c.Oui),$($c.Non)" }
    $lignes | Out-File -FilePath $FichierFournisseurs -Encoding ASCII -Force
}

# =====================================================================
# FONCTIONS - Apprentissage "verifier le corps" (par adresse EXACTE)
# Important: deux expediteurs du meme fournisseur peuvent avoir un
# comportement different (ex: une boite aux lettres d'accuses de
# reception automatiques vs une representante qui repond en texte
# libre dans le corps) -- la cle est donc l'adresse complete, jamais
# le domaine ou le nom du fournisseur.
# =====================================================================

function Get-CompteursCorps {
    param([string]$Adresse)
    $nbCorps = 0; $nbPdf = 0
    if (Test-Path $FichierComportementCorps) {
        foreach ($ligne in Get-Content $FichierComportementCorps) {
            $champs = $ligne -split ","
            if ($champs.Count -ge 3 -and $champs[0].Trim().ToLower() -eq $Adresse.ToLower()) {
                $nbCorps = [int]$champs[1]
                $nbPdf = [int]$champs[2]
                break
            }
        }
    }
    return @{ Corps = $nbCorps; Pdf = $nbPdf }
}

function Get-StatutCorpsConnu {
    param([string]$Adresse)
    $c = Get-CompteursCorps $Adresse
    if ($c.Corps -ge $SeuilConfianceCorps -and $c.Pdf -eq 0) { return "CORPS" }
    if ($c.Pdf -ge $SeuilConfianceCorps -and $c.Corps -eq 0) { return "PDF" }
    return "INCERTAIN"
}

function Set-ReponseCorps {
    param([string]$Adresse, [bool]$VerifierCorps)
    $c = Get-CompteursCorps $Adresse
    # Une reponse qui contredit le pattern etabli remet l'autre compteur a
    # zero plutot que de laisser les deux s'accumuler en parallele -- on
    # veut refleter le comportement le plus RECENT de cet expediteur.
    if ($VerifierCorps) { $c.Corps++; $c.Pdf = 0 } else { $c.Pdf++; $c.Corps = 0 }

    $lignes = @()
    $trouve = $false
    if (Test-Path $FichierComportementCorps) {
        foreach ($ligne in Get-Content $FichierComportementCorps) {
            $champs = $ligne -split ","
            if ($champs.Count -ge 3 -and $champs[0].Trim().ToLower() -eq $Adresse.ToLower()) {
                $lignes += "$Adresse,$($c.Corps),$($c.Pdf)"
                $trouve = $true
            } else {
                $lignes += $ligne
            }
        }
    }
    if (-not $trouve) { $lignes += "$Adresse,$($c.Corps),$($c.Pdf)" }
    $lignes | Out-File -FilePath $FichierComportementCorps -Encoding ASCII -Force
}

function Test-ConversationTraitee {
    param([string]$ConvID)
    if (-not (Test-Path $FichierConversations)) { return $false }
    $contenu = Get-Content $FichierConversations
    return ($contenu -contains $ConvID)
}

function Set-ConversationTraitee {
    param([string]$ConvID)
    Add-Content -Path $FichierConversations -Value $ConvID -Encoding ASCII
}

function Write-JournalEntry {
    param([string]$Expediteur, [string]$Statut, [string]$Details)
    $detailsPropre = $Details -replace "[\r\n]+", " | " -replace ",", ";"
    $horodatage = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $FichierJournal -Value "$horodatage,$Expediteur,$Statut,$detailsPropre" -Encoding ASCII
}

# =====================================================================
# FONCTIONS - Extraction PDF via Claude
# =====================================================================

function Get-NumeroBC {
    param([string]$Texte)
    $m = [regex]::Match($Texte, '(?<![0-9])90[0-9]{5,6}(?![0-9])')
    if ($m.Success) { return $m.Value }
    return ""
}

function Get-TousNumerosBC {
    param([string]$Texte)
    $resultats = @()
    $matches = [regex]::Matches($Texte, '(?<![0-9])90[0-9]{5,6}(?![0-9])')
    foreach ($m in $matches) {
        if ($resultats -notcontains $m.Value) { $resultats += $m.Value }
    }
    return $resultats
}

# Fournisseurs dont les PDF collent parfois plusieurs accuses de reception
# bout a bout, chacun pour un bon de commande Gromec different.
$Script:FournisseursPdfMultiBC = @("aalberts-ips.com")

function Test-FournisseurPdfMultiBC {
    param([string]$AdresseExpediteur)
    if ([string]::IsNullOrWhiteSpace($AdresseExpediteur)) { return $false }
    foreach ($dom in $Script:FournisseursPdfMultiBC) {
        if ($AdresseExpediteur -like "*$dom*") { return $true }
    }
    return $false
}

function Get-NumerosBCDansPDF {
    # Retourne la liste des bons de commande Gromec presents dans le PDF.
    # Sert uniquement a detecter les PDF multi-BC : si 0 ou 1 numero est
    # trouve, l'appelant garde le traitement normal a un seul BC.
    param([string]$CheminPDF)
    try {
        $b64 = ConvertTo-Base64File $CheminPDF
        if ([string]::IsNullOrEmpty($b64)) { return @() }
        $prompt = @"
Ce document peut contenir PLUSIEURS accuses de reception distincts, chacun
pour un bon de commande Gromec different (le numero de commande du CLIENT,
format 90XXXXX, aussi etiquete "P.O. NUMBER", "Customer Order No", "Votre
commande"). N'inclus PAS les numeros de commande internes du fournisseur.

Enumere les numeros de bon de commande Gromec distincts presents, un par
ligne, sans rien d'autre. Si tu n'en trouves aucun, ecris AUCUN.
"@
        $reponse = Invoke-ClaudeDocument $b64 $prompt
        if ($reponse -like "ERREUR:*") {
            Write-Log "WARN  Detection multi-BC : $reponse"
            return @()
        }
        $trouves = @()
        foreach ($ligne in ($reponse -split "`r?`n")) {
            $m = [regex]::Match($ligne.Trim(), '(?<![0-9])90[0-9]{5,6}(?![0-9])')
            if ($m.Success -and $trouves -notcontains $m.Value) { $trouves += $m.Value }
        }
        return $trouves
    } catch {
        Write-Log "WARN  Detection multi-BC : $($_.Exception.Message)"
        return @()
    }
}

function Get-ItemsFournisseur {
    # $BCCible : renseigne uniquement quand un PDF contient plusieurs accuses
    # de reception colles bout a bout (voir Get-NumerosBCDansPDF). Restreint
    # l'extraction aux lignes d'un seul bon de commande.
    param([string]$CheminPDF, [string]$NomFournisseur = "", [string]$BCCible = "")
    $dictInfo = Get-DictionnaireFournisseurs
    $correctionsTexte = Get-CorrectionsUtilisateur $NomFournisseur
    $b64 = ConvertTo-Base64File $CheminPDF
    if ([string]::IsNullOrEmpty($b64)) { return $null }

    $prompt = @"
Tu es expert en verification de commandes industrielles pour Gromec Inc.
Lis ce bon de confirmation fournisseur et extrais TOUS les articles.
$(if ($BCCible -ne "") { @"

RESTRICTION IMPORTANTE: ce document contient PLUSIEURS accuses de reception
pour des bons de commande Gromec differents. Tu ne dois extraire QUE les
lignes du bon de commande $BCCible et IGNORER completement les lignes des
autres bons de commande. Le 5e champ de la ligne FOURNISSEUR doit etre $BCCible.

"@ })
DICTIONNAIRE PAR FOURNISSEUR:
$($dictInfo.Dict)

REGLES GENERALES:
$($dictInfo.Regles)
$(if ($correctionsTexte -ne "") { "`nCORRECTIONS DE L'UTILISATEUR (erreurs passees a eviter):`n$correctionsTexte`n" })
Cherche aussi le numero de bon de commande GROMEC (pas le numero de confirmation
du fournisseur) -- format typique 90XXXXX (7-8 chiffres commencant par 90).
Ce numero peut apparaitre sous plusieurs etiquettes selon le fournisseur, par exemple:
"N bon de commande", "Bon de commande", "No de commande", "PO Number", "Purchase Order",
"Customer PO", "Order No", "Numero de commande", "Notre commande", "Votre commande".
CHAMP OBLIGATOIRE: le 5e champ de la ligne FOURNISSEUR doit TOUJOURS etre present,
meme vide (laisse-le vide entre les deux derniers | si vraiment introuvable, mais
cherche attentivement avant de conclure que c'est absent -- il est presque toujours
imprime quelque part sur le document, souvent pres du nom du client ou en en-tete.

NUMERO DE LIGNE: le premier champ apres ARTICLE| est le numero de ligne.
Si le document imprime des numeros de ligne explicites (ex: "Line No", "Ligne", "#")
qui ne sont PAS sequentiels (ex: 1, 3, 6, 7 avec des trous), utilise ces VRAIS numeros.
Sinon, numerote sequentiellement 1, 2, 3, etc.

RAPPORT D'ECARTS / ORDER DISCREPANCY: si le document contient DEUX colonnes de prix
(ex: "Masco Unit Price" ET "Customer Sent PO Unit Price"), utilise le prix du FOURNISSEUR
(Masco Unit Price, Supplier Price) comme prix unitaire, pas le "Customer Sent PO Unit Price".

IPEX / IPEX Inc.: le document a les colonnes Prix, Par, Multiplicateur, Prix unitaire, Prix cumulatif.
netUnit = la colonne "Prix unitaire" (le prix net par unite).
NE PAS utiliser la colonne "Multiplicateur" (c'est le facteur de rabais sur le prix de liste, PAS un prix).
NE PAS multiplier Prix par Multiplicateur. La colonne "Prix unitaire" contient deja le bon prix net.

Reponds STRICTEMENT dans ce format, rien d'autre:
FOURNISSEUR|NomFournisseur|NumConfirmationFournisseur|CAD_ou_USD|NumeroBCGromec
ARTICLE|1|CODE|5|10.5800|description complete de la ligne
ARTICLE|2|CODE2|3|25.0000|description
Si aucun article trouve: ecrire AUCUN_ARTICLE
"@

    $reponse = Invoke-ClaudeDocument $b64 $prompt
    if ($reponse -like "ERREUR:*") { return @{ Erreur = $reponse } }

    $items = @()
    $nomFournisseur = ""
    $devise = "CAD"
    $bcGromec = ""

    foreach ($ligne in ($reponse -split "`r`n|`n")) {
        $l = $ligne.Trim()
        if ($l.StartsWith("FOURNISSEUR|")) {
            $champs = $l -split '\|'
            if ($champs.Count -ge 5) {
                $nomFournisseur = $champs[1]
                $devise = $champs[3]
                $bcGromec = $champs[4].Trim()
            } elseif ($champs.Count -ge 4) {
                $nomFournisseur = $champs[1]
                $devise = $champs[3]
            }
        } elseif ($l.StartsWith("ARTICLE|")) {
            $champs = $l -split '\|'
            if ($champs.Count -ge 5) {
                $items += [PSCustomObject]@{
                    LineNbr = [int](ConvertTo-Nombre $champs[1])
                    Code    = $champs[2].Trim()
                    Qty     = ConvertTo-Nombre $champs[3]
                    NetUnit = ConvertTo-Nombre $champs[4]
                    RawLine = if ($champs.Count -ge 6) { $champs[5] } else { "" }
                }
            }
        }
    }

    Write-Audit "Extraction PDF fournisseur ($CheminPDF)" "$reponse"

    return @{
        Items          = $items
        NomFournisseur = $nomFournisseur
        Devise         = $devise
        BCGromec       = $bcGromec
        Erreur         = $null
        TexteBrut      = $reponse
    }
}

function Get-ItemsFournisseurDepuisCorps {
    # Meme contrat de sortie que Get-ItemsFournisseur (Items/NomFournisseur/
    # Devise/BCGromec/Erreur) pour pouvoir reutiliser Find-TousLesMatches sans
    # aucune modification. Utilisee quand le fournisseur ecrit les ecarts en
    # texte libre dans le corps du courriel plutot que dans un PDF chiffre
    # (le PDF joint, s'il y en a un, n'est alors qu'une copie du PO original
    # et ne contient PAS les nouveaux prix/quantites).
    #
    # Important: on analyse SEULEMENT le dernier message recu (avant la
    # chaine citee en dessous, du genre "--- Forwarded Message ---" ou
    # "De: ... Envoye: ..."), jamais toute la chaine -- le format de
    # citation varie trop d'un client courriel a l'autre pour etre fiable,
    # et le dernier message est de toute facon celui qui contient la
    # reponse pertinente.
    param([string]$CorpsMessage, [string]$Sujet, [array]$Images = @(), [string]$NomFournisseur = "")

    $dictInfo = Get-DictionnaireFournisseurs
    $correctionsTexte = Get-CorrectionsUtilisateur $NomFournisseur

    $prompt = @"
Tu es expert en verification de commandes industrielles pour Gromec Inc.
Un fournisseur a repondu en TEXTE LIBRE dans le corps d'un courriel (pas dans
un PDF chiffre) pour signaler des ecarts sur une commande -- typiquement des
corrections de prix ou de quantite sur certaines lignes seulement.

Voici UNIQUEMENT le dernier message recu (ignore tout texte de citation/chaine
en dessous, comme "Forwarded Message", "De: ... Envoye: ...", ou des lignes
commencant par ">"):

SUJET: $Sujet

CORPS:
$CorpsMessage

DICTIONNAIRE PAR FOURNISSEUR:
$($dictInfo.Dict)

REGLES GENERALES:
$($dictInfo.Regles)
$(if ($correctionsTexte -ne "") { "`nCORRECTIONS DE L'UTILISATEUR (erreurs passees a eviter):`n$correctionsTexte`n" })
Cherche le numero de bon de commande GROMEC (format 90XXXXX, 7-8 chiffres
commencant par 90) s'il apparait dans ce texte.

Pour chaque article mentionne avec un ecart, identifie le code (souvent le
CODE MANUF du fournisseur, pas le code SAP Gromec), la quantite si mentionnee
(laisse vide/0 si seul le prix est corrige), et le nouveau prix unitaire si
mentionne (laisse vide si seule la quantite est corrigee).

ATTENTION -- TABLEAUX STRUCTURES: certains fournisseurs (ex: BMI) repondent
avec un tableau ligne par ligne contenant des colonnes du genre "QTE COM."
(quantite commandee/demandee) et "QTE PROP." (quantite proposee/disponible
par le fournisseur). Si ces deux colonnes existent et different pour une
ligne, c'est un ECART DE QUANTITE meme si le texte libre du message ne le
mentionne pas explicitement (le message peut ne parler que des ecarts de
prix). Dans ce cas, prends la quantite PROPOSEE par le fournisseur comme
valeur QTE de la ligne. Passe TOUT le tableau, ligne par ligne, meme les
lignes non mentionnees dans le texte libre -- ne te fie pas seulement aux
numeros de ligne cites en texte.

ATTENTION -- VENTE PAR CAISSE/BOITE: certains fournisseurs indiquent qu'un
article est vendu uniquement par multiple d'une unite d'emballage, sans
donner de nouvelle quantite exacte, ex: "Ligne 1 vendue en caisse de 4X",
"vendu par boite de 12". Dans ce cas tu ne connais pas la quantite finale
(elle depend de la quantite d'origine commandee, que tu n'as pas ici) --
laisse le champ QTE a 0 mais remplis le champ CAISSE avec la taille de
l'emballage mentionnee (4, 12, etc.). Si aucune contrainte de caisse/boite
n'est mentionnee pour la ligne, ecris 0 dans CAISSE.

IMPORTANT -- NUMERO DE LIGNE: si le fournisseur reference une ligne par son
numero dans le PO original (ex: "Ligne 1", "ligne 9") SANS donner de code
produit pour cette ligne, mets ce numero de ligne du PO dans le premier
champ (apres ARTICLE|) et laisse CODE vide -- ca permettra de retrouver la
bonne ligne du PO Gromec par sa position. Ne mets un numero sequentiel
arbitraire (1, 2, 3...) que si aucun numero de ligne explicite n'est donne
ET qu'un code produit permet d'identifier l'article autrement.

Reponds STRICTEMENT dans ce format, rien d'autre:
FOURNISSEUR|NomFournisseur||CAD_ou_USD|NumeroBCGromec
ARTICLE|1|CODE|QTE|PRIX|CAISSE|texte original de la ligne
ARTICLE|2|CODE2|QTE|PRIX|CAISSE|texte original de la ligne
Si aucun article avec ecart trouve dans ce texte: ecrire AUCUN_ARTICLE
Si la quantite n'est pas mentionnee pour une ligne, ecris 0 dans le champ QTE.
Si le prix n'est pas mentionne pour une ligne, ecris 0 dans le champ PRIX.
Si aucune contrainte de caisse/boite, ecris 0 dans le champ CAISSE.
"@

    if ($Images.Count -gt 0) {
        $prompt = @"
ATTENTION -- IMAGE(S): certains fournisseurs collent une CAPTURE D'ECRAN des
prix/quantites corriges directement dans le corps du courriel au lieu
d'ecrire le texte (ex: OS&B). Regarde attentivement la ou les image(s)
jointes ci-dessous -- c'est probablement la que se trouvent les vraies
corrections, meme si le texte du message dit seulement "voir plus bas" ou
"voir en piece jointe" sans autre detail.

$prompt
"@
        $reponse = Invoke-ClaudeMessageAvecImages $prompt $Images
    } else {
        $reponse = Invoke-ClaudeMessage "" $prompt
    }
    if ($reponse -like "ERREUR:*") { return @{ Erreur = $reponse } }

    $items = @()
    $nomFournisseur = ""
    $devise = "CAD"
    $bcGromec = ""

    foreach ($ligne in ($reponse -split "`r`n|`n")) {
        $l = $ligne.Trim()
        if ($l.StartsWith("FOURNISSEUR|")) {
            $champs = $l -split '\|'
            if ($champs.Count -ge 5) {
                $nomFournisseur = $champs[1]
                $devise = $champs[3]
                $bcGromec = $champs[4].Trim()
            }
        } elseif ($l.StartsWith("ARTICLE|")) {
            $champs = $l -split '\|'
            if ($champs.Count -ge 5) {
                # Format attendu: ARTICLE|N|CODE|QTE|PRIX|CAISSE|RawLine (CAISSE et RawLine optionnels
                # pour compatibilite avec d'anciennes reponses ne respectant pas le nouveau format)
                $caisseVal = 0
                $rawVal = ""
                if ($champs.Count -ge 7) {
                    try { $caisseVal = [int]([double]($champs[5].Trim() -replace ",", ".")) } catch { $caisseVal = 0 }
                    $rawVal = $champs[6]
                } elseif ($champs.Count -eq 6) {
                    $rawVal = $champs[5]
                }
                $items += [PSCustomObject]@{
                    LineNbr    = [int](ConvertTo-Nombre $champs[1])
                    Code       = $champs[2].Trim()
                    Qty        = ConvertTo-Nombre $champs[3]
                    NetUnit    = ConvertTo-Nombre $champs[4]
                    CaisseSize = $caisseVal
                    RawLine    = $rawVal
                }
            }
        }
    }

    Write-Audit "Extraction corps du courriel (mode CORPS)" "$reponse"

    return @{
        Items          = $items
        NomFournisseur = $nomFournisseur
        Devise         = $devise
        BCGromec       = $bcGromec
        Erreur         = $null
        TexteBrut      = $reponse
    }
}

# ── Fonctions SAP DI API ─────────────────────────────────────────────────────
function Connect-SAPVerif {
    if ([string]::IsNullOrEmpty($Script:SAP_User) -or [string]::IsNullOrEmpty($Script:SAP_Password)) {
        throw "Credentials SAP manquants dans config.json (sap_user, sap_password)"
    }
    try {
        $diApiPaths = @(
            "C:\Program Files\SAP\SAP Business One DI API\Interop.SAPbobsCOM.dll",
            "C:\Program Files (x86)\SAP\SAP Business One DI API\Interop.SAPbobsCOM.dll",
            "C:\Program Files\sap\Data Transfer Workbench\Interop.SAPbobsCOM.dll"
        )
        $loaded = $false
        foreach ($p in $diApiPaths) {
            if (Test-Path $p) { Add-Type -Path $p -ErrorAction SilentlyContinue; $loaded = $true; break }
        }
        if (-not $loaded) { [System.Reflection.Assembly]::LoadWithPartialName("Interop.SAPbobsCOM") | Out-Null }
    } catch {}
    $company = New-Object -ComObject SAPbobsCOM.Company
    $company.Server       = $Script:SAP_Server
    $company.DbServerType = $Script:SAP_DbType
    $company.CompanyDB    = $Script:SAP_DB
    $company.UserName     = $Script:SAP_User
    $company.Password     = $Script:SAP_Password
    $company.UseTrusted   = $Script:SAP_UseTrusted
    $ret = $company.Connect()
    if ($ret -ne 0) {
        $errMsg = $company.GetLastErrorDescription()
        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($company)
        throw "Connexion SAP echouee ($ret) : $errMsg"
    }
    return $company
}

function Disconnect-SAPVerif {
    param($Company)
    if ($null -eq $Company) { return }
    try { $Company.Disconnect() } catch {}
    try { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Company) } catch {}
}

function Get-ItemsCommandeSAP {
    param([string]$NumeroBC)

    if ([string]::IsNullOrEmpty($NumeroBC)) { return $null }

    # Verifier le cache d'abord
    $fichierCache = Join-Path $DossierCachePO "$NumeroBC.json"
    if (Test-Path $fichierCache) {
        $age = (Get-Date) - (Get-Item $fichierCache).LastWriteTime
        if ($age.TotalDays -lt 30) {
            try {
                $cached = Get-Content $fichierCache -Raw | ConvertFrom-Json
                $items = @($cached.Items | ForEach-Object {
                    [PSCustomObject]@{
                        LineNbr = [int]$_.LineNbr; Article = $_.Article; CodeManuf = [string]$_.CodeManuf
                        Desc = [string]$_.Desc; Qty = [double]$_.Qty; Price = [double]$_.Price; RawLine = [string]$_.RawLine
                        Currency = [string]$_.Currency
                    }
                })
                Write-Audit "Extraction PO SAP (BC=$NumeroBC)" "SERVI DEPUIS LE CACHE local ($fichierCache) -- $($items.Count) article(s)."
                return @{ Items = $items; Entete = $cached.Entete; Erreur = $null; Source = "CACHE" }
            } catch {}
        }
    }

    $bcNum = $NumeroBC -replace "[^\d]", ""
    if ($bcNum -eq "") {
        Write-Log "WARN  Get-ItemsCommandeSAP : numero BC '$NumeroBC' sans chiffres -- ignore."
        return $null
    }

    $company = $null
    $rs = $null
    try {
        $company = Connect-SAPVerif
        $rs = $company.GetBusinessObject(300)  # BoRecordset

        # Recuperer les lignes du PO + SupCatNum/SWW en une seule requete
        $sql = "SELECT T1.""LineNum"", T1.""ItemCode"", T1.""Dscription"", T1.""Quantity"", T1.""Price"", T1.""Currency"", T1.""LineTotal"", T1.""LineStatus"", T0.""DocDate"", T0.""NumAtCard"", T0.""Comments"", T0.""CardCode"", T0.""CardName"", T0.""DocStatus"", T2.""SupCatNum"", T2.""SWW"" FROM ""OPOR"" T0 INNER JOIN ""POR1"" T1 ON T0.""DocEntry"" = T1.""DocEntry"" LEFT JOIN ""OITM"" T2 ON T2.""ItemCode"" = T1.""ItemCode"" WHERE T0.""DocNum"" = $bcNum ORDER BY T1.""LineNum"""
        $rs.DoQuery($sql)

        if ($rs.RecordCount -eq 0) {
            return @{ Items = @(); Entete = @{}; Erreur = "PO $NumeroBC introuvable dans SAP" }
        }

        $items = @()
        $entete = @{}
        $lineNbr = 1
        $nbFermees = 0
        while (-not $rs.EoF) {
            if ($entete.Count -eq 0) {
                $docDateStr = ""
                try { $docDateStr = ([datetime]$rs.Fields.Item("DocDate").Value).ToString("yyyy-MM-dd") } catch {}
                $entete = @{
                    dateDocument       = $docDateStr
                    conditionsPaiement = ""
                    dateLivraison      = ""
                    noCompteAchete     = ""
                    fournisseurNom     = [string]$rs.Fields.Item("CardName").Value
                    fournisseurCode    = [string]$rs.Fields.Item("CardCode").Value
                    fournisseurAdresse1 = ""
                    fournisseurAdresse2 = ""
                    fournisseurPays    = ""
                    fournisseurTel     = ""
                    fournisseurAttention = ""
                    docStatus          = [string]$rs.Fields.Item("DocStatus").Value
                }
            }
            $lineStatus = [string]$rs.Fields.Item("LineStatus").Value
            if ($lineStatus -ne "C") {
                $itemCode = [string]$rs.Fields.Item("ItemCode").Value
                $dscr     = [string]$rs.Fields.Item("Dscription").Value
                $qty      = [double]$rs.Fields.Item("Quantity").Value
                $price    = [double]$rs.Fields.Item("Price").Value
                $codeManuf = [string]$rs.Fields.Item("SupCatNum").Value
                if ([string]::IsNullOrWhiteSpace($codeManuf)) { $codeManuf = [string]$rs.Fields.Item("SWW").Value }
                if ($null -eq $codeManuf) { $codeManuf = "" }
                $items += [PSCustomObject]@{
                    LineNbr    = $lineNbr
                    Article    = $itemCode
                    CodeManuf  = $codeManuf.Trim()
                    Desc       = $dscr
                    Qty        = $qty
                    Price      = $price
                    Currency   = [string]$rs.Fields.Item("Currency").Value
                    LineTotal  = [double]$rs.Fields.Item("LineTotal").Value
                    LineStatus = $lineStatus
                    RawLine    = "SAP|$lineNbr|$itemCode|$dscr|$qty|$price"
                }
            } else {
                $nbFermees++
            }
            $lineNbr++
            $rs.MoveNext()
        }

        if ($nbFermees -gt 0) {
            Write-Log "INFO  BC $NumeroBC -- $nbFermees ligne(s) fermee(s) dans SAP ignoree(s)."
        }
        if ($entete.docStatus -eq "C") {
            Write-Log "AVERT BC $NumeroBC est FERMEE dans SAP (DocStatus=C) -- verification quand meme."
        }

        # Mettre en cache
        if ($items.Count -gt 0) {
            try {
                @{ Items = $items; Entete = $entete } | ConvertTo-Json -Depth 5 | Set-Content $fichierCache -Encoding UTF8
            } catch {}
        }

        Write-Audit "Extraction PO SAP (BC=$NumeroBC)" "SAP DI API -- $($items.Count) article(s) recupere(s)."
        return @{ Items = $items; Entete = $entete; Erreur = $null; Source = "SAP" }
    } catch {
        Write-Log "WARN  Get-ItemsCommandeSAP echoue pour BC=$NumeroBC : $($_.Exception.Message)"
        return $null
    } finally {
        if ($null -ne $rs) { try { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($rs) } catch {} }
        Disconnect-SAPVerif $company
    }
}
# ──────────────────────────────────────────────────────────────────────────────

function Get-ItemsCommandeGromec {
    param([string]$CheminPDF, [string]$NumeroBC = "")

    # Cache par numero de BC
    if ($NumeroBC -ne "") {
        $fichierCache = Join-Path $DossierCachePO "$NumeroBC.json"
        if (Test-Path $fichierCache) {
            $age = (Get-Date) - (Get-Item $fichierCache).LastWriteTime
            if ($age.TotalDays -lt 30) {
                try {
                    $cached = Get-Content $fichierCache -Raw | ConvertFrom-Json
                    $items = @($cached.Items | ForEach-Object {
                        [PSCustomObject]@{
                            LineNbr = [int]$_.LineNbr; Article = $_.Article; CodeManuf = $_.CodeManuf
                            Desc = $_.Desc; Qty = [double]$_.Qty; Price = [double]$_.Price; RawLine = $_.RawLine
                        }
                    })
                    Write-Audit "Extraction PO Gromec envoye (BC=$NumeroBC)" "SERVI DEPUIS LE CACHE local ($fichierCache) -- pas d'appel Claude, $($items.Count) article(s)."
                    return @{ Items = $items; Entete = $cached.Entete; Erreur = $null }
                } catch {}
            }
        }
    }

    $b64 = ConvertTo-Base64File $CheminPDF
    if ([string]::IsNullOrEmpty($b64)) { return $null }

    $prompt = @"
Tu lis un bon de commande Gromec Inc. envoye a un fournisseur.
Extrais chaque ligne article, ainsi que les informations d'entete du document.

Format STRICT -- une ligne ENTETE (une seule fois, en premier), puis une ligne LIGNE par article:
ENTETE|DateDocument|ConditionsPaiement|DateLivraison|NoCompteAchete|FournisseurNom|FournisseurAdresse1|FournisseurAdresse2|FournisseurPays|FournisseurTel|FournisseurAttention
LIGNE|1|NumArticleSAP|CodeManuf|Description|Quantite|PrixUnitaire

Pour ENTETE:
- DateDocument: date du document (ex: 7/7/2026)
- ConditionsPaiement: conditions de paiement (ex: 2% 20 DU MOIS SUIVANT)
- DateLivraison: date de livraison demandee
- NoCompteAchete: numero de compte "Acheté à" (souvent format F0xxxxx)
- FournisseurNom: nom du fournisseur (ligne "Acheté à")
- FournisseurAdresse1: premiere ligne d'adresse (rue)
- FournisseurAdresse2: ville, province, code postal sur une ligne
- FournisseurPays: pays
- FournisseurTel: telephone du fournisseur
- FournisseurAttention: "A l'attention de" si present, sinon vide

Pour LIGNE:
- NumArticleSAP: numero d'article exactement comme imprime sur le document
  (colonne "# Produit" ou "Item no."), SANS ajouter de zeros au debut --
  copie exactement les caracteres imprimes, qu'il soit numerique ou
  alphanumerique (ex: "PT6171190" reste "PT6171190", "203050" reste
  "203050", ne jamais le transformer en "0000203050")
- CodeManuf: code fabricant si present, sinon laisser vide
- PrixUnitaire: prix unitaire 4 decimales
- Rien d'autre que les lignes ENTETE| et LIGNE|
"@

    $reponse = Invoke-ClaudeDocument $b64 $prompt
    if ($reponse -like "ERREUR:*") { return @{ Erreur = $reponse } }

    $items = @()
    $entete = @{}
    foreach ($ligne in ($reponse -split "`r`n|`n")) {
        $l = $ligne.Trim()
        if ($l.StartsWith("ENTETE|")) {
            $champs = $l -split '\|'
            if ($champs.Count -ge 11) {
                $entete = @{
                    dateDocument         = $champs[1].Trim()
                    conditionsPaiement   = $champs[2].Trim()
                    dateLivraison        = $champs[3].Trim()
                    noCompteAchete       = $champs[4].Trim()
                    fournisseurNom       = $champs[5].Trim()
                    fournisseurAdresse1  = $champs[6].Trim()
                    fournisseurAdresse2  = $champs[7].Trim()
                    fournisseurPays      = $champs[8].Trim()
                    fournisseurTel       = $champs[9].Trim()
                    fournisseurAttention = $champs[10].Trim()
                }
            }
        } elseif ($l.StartsWith("LIGNE|")) {
            $champs = $l -split '\|'
            if ($champs.Count -ge 7) {
                $items += [PSCustomObject]@{
                    LineNbr   = [int](ConvertTo-Nombre $champs[1])
                    Article   = $champs[2].Trim()
                    CodeManuf = $champs[3].Trim()
                    Desc      = $champs[4].Trim()
                    Qty       = ConvertTo-Nombre $champs[5]
                    Price     = ConvertTo-Nombre $champs[6]
                    RawLine   = $l
                }
            }
        }
    }
    if ($NumeroBC -ne "" -and $items.Count -gt 0) {
        try {
            @{ Items = $items; Entete = $entete } | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $DossierCachePO "$NumeroBC.json") -Encoding UTF8
        } catch {}
    }

    Write-Audit "Extraction PO Gromec envoye ($CheminPDF, BC=$NumeroBC)" "$reponse"

    return @{ Items = $items; Entete = $entete; Erreur = $null; TexteBrut = $reponse }
}

# =====================================================================
# FONCTIONS - Matching (deterministe + IA en secours)
# =====================================================================

function ConvertTo-Nombre {
    param($Valeur)
    if ($null -eq $Valeur) { return 0.0 }
    $t = ([string]$Valeur).Trim() -replace '[\$€£\s]', '' -replace ',', '.'
    $n = 0.0
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
    return 0.0
}

function Format-CodeNormalise {
    param([string]$Code)
    if ([string]::IsNullOrEmpty($Code)) { return "" }
    $r = $Code.ToUpper().Trim() -replace "-", "" -replace " ", ""
    $r = $r.TrimStart("0")
    if ($r -eq "") { $r = "0" }
    return $r
}

function Get-StatutLigne {
    param([double]$PrixSap, [double]$PrixPdf, [double]$QtySap, [double]$QtyPdf)
    $tolPrix = [Math]::Max([double]$Script:ParamTolerancePrix, 0.005 * [Math]::Abs($PrixSap))
    if ([Math]::Abs($PrixPdf - $PrixSap) -gt $tolPrix -or [Math]::Abs($QtyPdf - $QtySap) -gt 0.0001) { return "ECART" }
    return "OK"
}

function Find-MatchesDeterministe {
    param($SapItems, $PdfItems)

    $resultats = @()
    $pdfUtilises = @{}
    $sapNonTrouves = @()
    foreach ($sap in $SapItems) {
        $matchIdx = -1

        # 1. Code exact (CodeManuf ou dans Desc)
        for ($j = 0; $j -lt $PdfItems.Count; $j++) {
            if ($pdfUtilises.ContainsKey($j)) { continue }
            $pdfCodeBrut = [string]$PdfItems[$j].Code
            if (-not [string]::IsNullOrWhiteSpace($pdfCodeBrut)) {
                $pdfUp = $pdfCodeBrut.Trim().ToUpper()
                $sapManuf = [string]$sap.CodeManuf
                $sapDesc  = [string]$sap.Desc
                if (($sapManuf -ne "" -and $sapManuf.Trim().ToUpper() -eq $pdfUp) -or
                    ($pdfUp.Length -ge 4 -and $sapDesc -ne "" -and $sapDesc.ToUpper().Contains($pdfUp))) { $matchIdx = $j; break }
            }
        }

        # 2. Code normalise (CodeManuf et Desc)
        if ($matchIdx -eq -1) {
            $nSap = Format-CodeNormalise $sap.CodeManuf
            $nDesc = Format-CodeNormalise $sap.Desc
            for ($j = 0; $j -lt $PdfItems.Count; $j++) {
                if ($pdfUtilises.ContainsKey($j)) { continue }
                $nPdf = Format-CodeNormalise $PdfItems[$j].Code
                if ($nPdf.Length -ge 4 -and (($nSap.Length -ge 4 -and $nPdf -eq $nSap) -or
                    ($nDesc.Length -ge 4 -and $nDesc.Contains($nPdf)))) { $matchIdx = $j; break }
            }
        }

        # 3. Code PDF trouve dans la ligne brute / description SAP
        if ($matchIdx -eq -1) {
            for ($j = 0; $j -lt $PdfItems.Count; $j++) {
                if ($pdfUtilises.ContainsKey($j)) { continue }
                $nCode = Format-CodeNormalise $PdfItems[$j].Code
                if ($nCode.Length -ge 6) {
                    $nManuf = Format-CodeNormalise $sap.CodeManuf
                    if (([string]$sap.RawLine).ToUpper().Contains($nCode) -or ([string]$sap.Desc).ToUpper().Contains($nCode) -or ($nManuf.Length -ge 6 -and $nManuf.Contains($nCode))) {
                        if ($sap.Price -le 0 -or $PdfItems[$j].NetUnit -le 0 -or
                            [Math]::Abs($PdfItems[$j].NetUnit - $sap.Price) / $sap.Price -le 0.30) {
                            $matchIdx = $j; break
                        }
                    }
                }
            }
        }

        # 4. Suffix (7 derniers caracteres)
        if ($matchIdx -eq -1) {
            $nSap = Format-CodeNormalise $sap.CodeManuf
            if ($nSap.Length -ge 7) {
                $suffSap = $nSap.Substring($nSap.Length - 7)
                for ($j = 0; $j -lt $PdfItems.Count; $j++) {
                    if ($pdfUtilises.ContainsKey($j)) { continue }
                    $nPdf = Format-CodeNormalise $PdfItems[$j].Code
                    if ($nPdf.Length -ge 7 -and $nPdf.Substring($nPdf.Length - 7) -eq $suffSap) { $matchIdx = $j; break }
                }
            }
        }

        # 5. Numero de ligne -- SEULEMENT si le prix est aussi proche (tolerance 20%)
        #    pour eviter les faux positifs quand le fournisseur utilise ses propres
        #    numeros de ligne qui ne correspondent pas au PO Gromec.
        if ($matchIdx -eq -1 -and $sap.LineNbr -gt 0) {
            for ($j = 0; $j -lt $PdfItems.Count; $j++) {
                if ($pdfUtilises.ContainsKey($j)) { continue }
                if ($PdfItems[$j].LineNbr -eq $sap.LineNbr) {
                    $prixProche = ($sap.Price -gt 0 -and $PdfItems[$j].NetUnit -gt 0 -and
                        [Math]::Abs($PdfItems[$j].NetUnit - $sap.Price) / $sap.Price -le 0.20)
                    if ($prixProche) { $matchIdx = $j; break }
                }
            }
        }

        if ($matchIdx -ge 0) {
            $pdfUtilises[$matchIdx] = $true
            $pdf = $PdfItems[$matchIdx]
            $dU = $pdf.NetUnit - $sap.Price
            $dQ = $pdf.Qty - $sap.Qty
            $statut = Get-StatutLigne $sap.Price $pdf.NetUnit $sap.Qty $pdf.Qty
            $resultats += [PSCustomObject]@{
                SapLineNbr = $sap.LineNbr; SapArticle = $sap.Article; SapCodeManuf = $sap.CodeManuf
                SapDesc = $sap.Desc; SapQty = $sap.Qty; SapPrice = $sap.Price
                PdfCode = $pdf.Code; PdfQty = $pdf.Qty; PdfUnit = $pdf.NetUnit
                DiffUnit = $dU; DiffTotal = $dU * $sap.Qty; DiffQty = $dQ
                Statut = $statut; Methode = "Code"; Confiance = 1.0; EstIA = $false
            }
        } else {
            $sapNonTrouves += $sap
        }
    }

    $pdfNonUtilises = @()
    for ($j = 0; $j -lt $PdfItems.Count; $j++) {
        if (-not $pdfUtilises.ContainsKey($j)) { $pdfNonUtilises += $PdfItems[$j] }
    }

    return @{ Resultats = $resultats; SapNonTrouves = $sapNonTrouves; PdfNonUtilises = $pdfNonUtilises }
}

function Find-MatchesIA {
    param($SapNonTrouves, $PdfNonUtilises)

    if ($SapNonTrouves.Count -eq 0 -or $PdfNonUtilises.Count -eq 0) { return @() }

    $SapNonTrouves  = @($SapNonTrouves)
    $PdfNonUtilises = @($PdfNonUtilises)
    $lignesSap = @()
    for ($i = 0; $i -lt $SapNonTrouves.Count; $i++) {
        $x = $SapNonTrouves[$i]; $d = [string]$x.Desc
        $lignesSap += "SAP[$i] Art:$($x.Article) Code:$($x.CodeManuf) Desc:$($d.Substring(0,[Math]::Min(50,$d.Length))) Qte:$($x.Qty) Prix:$($x.Price)"
    }
    $lignesPdf = @()
    for ($i = 0; $i -lt $PdfNonUtilises.Count; $i++) {
        $x = $PdfNonUtilises[$i]; $d = [string]$x.RawLine
        $lignesPdf += "PDF[$i] Code:$($x.Code) Qte:$($x.Qty) Unit:$($x.NetUnit) Desc:$($d.Substring(0,[Math]::Min(40,$d.Length)))"
    }
    $sl = $lignesSap -join "`n"
    $pl = $lignesPdf -join "`n"

    $prompt = @"
Expert commandes industrielles. Trouve correspondances SAP<->PDF pour les articles NON APPARIES.

STRATEGIES:
1. Code similaire (zeros en tete, tirets ignores)
2. Description semantique: TEE=TE, ELBOW=COUDE, REDUCER=REDUCTEUR, CAP=CAPUCHON, COUPLING=MANCHON, BUSHING=REDUCTION, WYE=YEE, BEND=COUDE, SS316=INOX316, BLK=NOIR, GALV=GALVANISE
3. Si 1 SAP non trouve ET 1 PDF non utilise -> forcer match, confiance 0.82 minimum
4. Cherche le numero de piece dans la DESCRIPTION SAP

SAP:
$sl

PDF:
$pl

Reponds UNIQUEMENT dans ce format, une ligne par match:
MATCH|sap_index|pdf_index|confiance|raison courte
Exemple: MATCH|0|2|0.95|meme code normalise
"@

    $reponse = ""
    try { $reponse = [string](Invoke-ClaudeMessage "" $prompt) } catch {
        Write-Log "WARN  Matching IA indisponible : $($_.Exception.Message)"
        return @()
    }
    $iaRes = @()
    $sapPris = @{}; $pdfPris = @{}
    foreach ($ligne in ($reponse -split "`r`n|`n")) {
        $l = $ligne.Trim()
        if ($l.StartsWith("MATCH|")) {
            $champs = $l -split '\|'
            if ($champs.Count -ge 5) {
                $si = -1; $pi = -1; $conf = 0.0
                try {
                    $si = [int]$champs[1].Trim(); $pi = [int]$champs[2].Trim()
                    $conf = [double]::Parse(($champs[3].Trim() -replace ",", "."), [System.Globalization.CultureInfo]::InvariantCulture)
                } catch { continue }
                if ($sapPris.ContainsKey($si) -or $pdfPris.ContainsKey($pi)) { continue }
                if ($conf -ge 0.6 -and $si -ge 0 -and $si -lt $SapNonTrouves.Count -and $pi -ge 0 -and $pi -lt $PdfNonUtilises.Count) {
                    $sapPris[$si] = $true; $pdfPris[$pi] = $true
                    $sap = $SapNonTrouves[$si]; $pdf = $PdfNonUtilises[$pi]
                    $dU = $pdf.NetUnit - $sap.Price
                    $dQ = $pdf.Qty - $sap.Qty
                    $statut = Get-StatutLigne $sap.Price $pdf.NetUnit $sap.Qty $pdf.Qty
                    $iaRes += [PSCustomObject]@{
                        SapLineNbr = $sap.LineNbr; SapArticle = $sap.Article; SapCodeManuf = $sap.CodeManuf
                        SapDesc = $sap.Desc; SapQty = $sap.Qty; SapPrice = $sap.Price
                        PdfCode = $pdf.Code; PdfQty = $pdf.Qty; PdfUnit = $pdf.NetUnit
                        DiffUnit = $dU; DiffTotal = $dU * $sap.Qty; DiffQty = $dQ
                        Statut = $statut; Methode = "IA: $($champs[4])"; Confiance = $conf; EstIA = $true
                    }
                }
            }
        }
    }
    return $iaRes
}

function Find-TousLesMatches {
    param($SapItems, $PdfItems)
    $det = Find-MatchesDeterministe $SapItems $PdfItems
    $resultats = @($det.Resultats)
    $iaMatches = Find-MatchesIA $det.SapNonTrouves $det.PdfNonUtilises
    $resultats += $iaMatches

    # Ajouter les SAP toujours non trouves apres IA (en NON_TROUVE)
    $clesMatchees = @{}
    foreach ($r in $resultats) { $clesMatchees["$($r.SapLineNbr)|$($r.SapArticle)"] = $true }
    foreach ($sap in $det.SapNonTrouves) {
        if (-not $clesMatchees.ContainsKey("$($sap.LineNbr)|$($sap.Article)")) {
            $resultats += [PSCustomObject]@{
                SapLineNbr = $sap.LineNbr; SapArticle = $sap.Article; SapCodeManuf = $sap.CodeManuf
                SapDesc = $sap.Desc; SapQty = $sap.Qty; SapPrice = $sap.Price
                PdfCode = ""; PdfQty = 0; PdfUnit = 0
                DiffUnit = 0; DiffTotal = 0; DiffQty = 0
                Statut = "NON_TROUVE"; Methode = ""; Confiance = 0; EstIA = $false
            }
        }
    }
    return $resultats
}

# =====================================================================
# FONCTIONS - Outlook (recherche Envoyes, categories)
# =====================================================================

function Find-CourrielEnvoyeCorrespondant {
    param($Namespace, $MailConfirmation, [string]$NumeroBC)

    $limiteDate = (Get-Date).AddDays(-$JoursRecherche)
    $limiteDateStr = $limiteDate.ToString("MM/dd/yyyy HH:mm")
    $adresseFournisseur = (Get-AdresseSMTP $MailConfirmation)

    $dossiersSent = @()
    try { $dossiersSent += $Namespace.GetDefaultFolder(5) } catch {}
    foreach ($store in $Namespace.Stores) {
        try {
            $sent = $store.GetDefaultFolder(5)
            if ($sent -and ($dossiersSent.Count -eq 0 -or $sent.EntryID -ne $dossiersSent[0].EntryID)) {
                $dossiersSent += $sent
            }
        } catch {}
    }

    $candidatsBCAvecPDF  = @()
    $candidatsBCSansPDF  = @()
    $candidatsFourn      = @()

    foreach ($sentFolder in $dossiersSent) {
        try {
            $filtre = "[SentOn] >= '$limiteDateStr'"
            $items = $sentFolder.Items.Restrict($filtre)
        } catch { continue }

        foreach ($item in $items) {
            if ($item.Class -ne 43) { continue }

            $sujetMatch = ($NumeroBC -ne "" -and $item.Subject -like "*$NumeroBC*")

            $aPDF = $false
            foreach ($pj in $item.Attachments) {
                if ($pj.FileName -like "*.pdf") { $aPDF = $true; break }
            }

            if ($sujetMatch) {
                if ($aPDF) { $candidatsBCAvecPDF += $item } else { $candidatsBCSansPDF += $item }
            }
        }

        $domainesAcceptes = @()
        if ($candidatsBCAvecPDF.Count -eq 0 -and $candidatsBCSansPDF.Count -eq 0) {
            $domaineFourn = ($adresseFournisseur -split "@")[-1].ToLower().Trim()
            $domainesAcceptes = @($domaineFourn)
            if ($Script:DomainesAlias.ContainsKey($domaineFourn)) {
                $domainesAcceptes += $Script:DomainesAlias[$domaineFourn]
            }
            foreach ($itemD in $items) {
                if ($itemD.Class -ne 43) { continue }
                $aPDF = $false
                foreach ($pj in $itemD.Attachments) {
                    if ($pj.FileName -like "*.pdf") { $aPDF = $true; break }
                }
                if ($aPDF) {
                    foreach ($dest in $itemD.Recipients) {
                        $domDest = ($dest.Address -split "@")[-1].ToLower().Trim()
                        if ($domainesAcceptes -contains $domDest) { $candidatsFourn += $itemD; break }
                    }
                }
            }
        }
    }

    Write-Audit "Recherche du courriel envoye" "NumeroBC recherche: '$NumeroBC'`nAdresse fournisseur: $adresseFournisseur`nCandidats BC+PDF: $($candidatsBCAvecPDF.Count)`nCandidats BC sans PDF: $($candidatsBCSansPDF.Count)`nCandidats par domaine (fallback, domaines acceptes: $($domainesAcceptes -join ', ')): $($candidatsFourn.Count)"

    # Priorite: BC + PDF > BC sans PDF > fournisseur + PDF
    # Parmi les candidats avec PDF, prendre le plus vieux ayant un sujet de commande, sinon le plus recent avec PDF
    if ($candidatsBCAvecPDF.Count -gt 0) {
        $avecSujetPO = @($candidatsBCAvecPDF | Where-Object { $_.Subject -like "*Commande*" -or $_.Subject -like "*Purchase Order*" -or $_.Subject -like "*Bon de commande*" })
        if ($avecSujetPO.Count -gt 0) {
            $choix = $avecSujetPO[-1]
            Write-Audit "Recherche du courriel envoye -- CHOIX" "Strategie: BC+PDF avec sujet de commande (le plus vieux)`nSujet: $($choix.Subject)`nEnvoye le: $($choix.SentOn)"
            return $choix  # le plus vieux avec sujet PO
        }
        $choix = $candidatsBCAvecPDF[0]
        Write-Audit "Recherche du courriel envoye -- CHOIX" "Strategie: BC+PDF (le plus recent, aucun sujet de commande trouve)`nSujet: $($choix.Subject)`nEnvoye le: $($choix.SentOn)"
        return $choix  # le plus recent avec PDF
    }
    if ($candidatsBCSansPDF.Count -gt 0) {
        $choix = $candidatsBCSansPDF[-1]
        Write-Audit "Recherche du courriel envoye -- CHOIX" "Strategie: BC sans PDF`nSujet: $($choix.Subject)`nEnvoye le: $($choix.SentOn)"
        return $choix
    }
    if ($candidatsFourn.Count -gt 0) {
        $choix = $candidatsFourn[-1]
        Write-Audit "Recherche du courriel envoye -- CHOIX" "Strategie: fallback domaine fournisseur`nSujet: $($choix.Subject)`nEnvoye le: $($choix.SentOn)"
        return $choix
    }
    Write-Audit "Recherche du courriel envoye -- CHOIX" "AUCUN courriel envoye trouve (les 3 strategies ont echoue)."
    return $null
}

function Save-PremierePDF {
    param($MailItem)
    foreach ($piece in $MailItem.Attachments) {
        if ($piece.FileName -like "*.pdf") {
            $chemin = Join-Path $env:TEMP "ps_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($piece.FileName)"
            $piece.SaveAsFile($chemin)
            return $chemin
        }
    }
    return ""
}

function Save-PDFConfirmationFournisseur {
    # Retourne la PJ PDF qui est la confirmation fournisseur (pas le BC Gromec).
    # Logique : si une seule PJ PDF -> la prendre.
    # Si plusieurs PJ PDF -> exclure celle dont le nom ressemble a un BC Gromec
    # (contient "Commande fournisseur" ou "Purchase Order" ou "Bon de commande").
    # En dernier recours, prendre la derniere PJ PDF (le BC Gromec est generalement le premier).
    param($MailItem)

    # Patterns pour identifier les BC Gromec (a exclure)
    # Exemples: "Commande fournisseur - 9006904.pdf", "Purchase Order - 9006904.pdf"
    $motsCleBC = @("Commande fournisseur", "Purchase Order", "Bon de commande", "PO_", "BC_")

    $pdfs = @()
    foreach ($piece in $MailItem.Attachments) {
        if ($piece.FileName -like "*.pdf") {
            $pdfs += $piece
        }
    }

    if ($pdfs.Count -eq 0) { return "" }
    if ($pdfs.Count -eq 1) {
        $chemin = Join-Path $env:TEMP "ps_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($pdfs[0].FileName)"
        $pdfs[0].SaveAsFile($chemin)
        return $chemin
    }

    # Plusieurs PDFs : chercher celui qui n'est PAS un BC Gromec
    $candidats = @()
    foreach ($piece in $pdfs) {
        $estBC = $false
        foreach ($mot in $motsCleBC) {
            if ($piece.FileName -like "*$mot*") { $estBC = $true; break }
        }
        if (-not $estBC) { $candidats += $piece }
    }

    # Si on a trouve des candidats non-BC, prendre le premier
    $choix = if ($candidats.Count -gt 0) { $candidats[0] } else { $pdfs[$pdfs.Count - 1] }
    $chemin = Join-Path $env:TEMP "ps_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($choix.FileName)"
    $choix.SaveAsFile($chemin)
    Write-Log "INFO  PDF confirmation selectionne : $($choix.FileName)"
    return $chemin
}

function Set-CategorieConfirmation {
    param($MailItem, [bool]$EstOK, [string]$Statut = "")

    $catOK = "Confirmation OK"
    $catEcart = "Confirmation - Ecart"
    $catNonTrouve = "Confirmation - Non trouve"

    $catsActuelles = $MailItem.Categories
    if ([string]::IsNullOrEmpty($catsActuelles)) { $catsActuelles = "" }
    $catActionRequise = "Action requise"
    $catsActuelles = $catsActuelles -replace [regex]::Escape($catOK), "" -replace [regex]::Escape($catEcart), "" -replace [regex]::Escape($catNonTrouve), "" -replace [regex]::Escape($catActionRequise), ""
    $catsActuelles = ($catsActuelles -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }) -join ", "

    if ($Script:EstActionRequise) {
        $nouvelleCategorie = "Action requise"
    } elseif ($Statut -eq "NON_TROUVE") {
        $nouvelleCategorie = $catNonTrouve
    } elseif ($EstOK) {
        $nouvelleCategorie = $catOK
    } else {
        $nouvelleCategorie = $catEcart
    }

    try {
        $ns = $MailItem.Application.GetNamespace("MAPI")
        $existe = $false
        foreach ($cat in $ns.Categories) { if ($cat.Name -eq $catNonTrouve) { $existe = $true; break } }
        if (-not $existe) { $ns.Categories.Add($catNonTrouve, 14) }  # 14 = olCategoryColorYellow
    } catch {}

    if ($catsActuelles -ne "") {
        $MailItem.Categories = "$catsActuelles, $nouvelleCategorie"
    } else {
        $MailItem.Categories = $nouvelleCategorie
    }
    $MailItem.Save()
}

function Set-PrefixeSujet {
    param($MailItem, [string]$Prefixe)
    try {
        $sujet = $MailItem.Subject
        if ($sujet -match '^\[.*?\]\s*') {
            $sujet = $sujet -replace '^\[.*?\]\s*', ''
        }
        $MailItem.Subject = "$Prefixe $sujet"
        $MailItem.Save()
    } catch {
        Write-Log "WARN  Impossible de modifier le sujet : $($_.Exception.Message)"
    }
}

# =====================================================================
# FONCTIONS - Rapport Excel (3 feuilles: Verification, Sommaire, Donnees_SAP)
# =====================================================================

function Write-RapportExcel {
    param([string]$Fournisseur, [string]$Sujet, [string]$StatutGlobal, $Resultats, [string]$Devise, [string]$NumeroCommande = "")

    if ($Resultats.Count -eq 0) { return }

    $excel = $null
    $classeur = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false

        $fichierExistait = Test-Path $FichierRapportExcel

        if ($fichierExistait) {
            $classeur = $excel.Workbooks.Open($FichierRapportExcel)
            $fsVerif = $classeur.Sheets.Item("Verification")
            $fsSommaire = $classeur.Sheets.Item("Sommaire")
            $fsDonnees = $classeur.Sheets.Item("Donnees_SAP")
        } else {
            $classeur = $excel.Workbooks.Add()
            $fsVerif = $classeur.Sheets.Item(1)
            $fsVerif.Name = "Verification"
            $hdrsV = @("Date","Fournisseur","Sujet","Ligne","Article SAP","Code Manuf.","Description","Qte SAP","Qte PDF","Diff Qte","Prix SAP","Prix PDF","Diff Unit.","Diff Total","Methode","Confiance","Statut")
            for ($c = 0; $c -lt $hdrsV.Count; $c++) { $fsVerif.Cells.Item(1, $c + 1) = $hdrsV[$c] }
            $fsVerif.Range("A1:Q1").Font.Bold = $true
            $fsVerif.Range("A1:Q1").Interior.Color = 0x5C3A1A

            $fsSommaire = $classeur.Sheets.Add([System.Reflection.Missing]::Value, $fsVerif)
            $fsSommaire.Name = "Sommaire"
            $hdrsS = @("Date","Fournisseur","Sujet","Statut","Nb ecarts","Nb non trouves","Total SAP","Total PDF","Devise")
            for ($c = 0; $c -lt $hdrsS.Count; $c++) { $fsSommaire.Cells.Item(1, $c + 1) = $hdrsS[$c] }
            $fsSommaire.Range("A1:I1").Font.Bold = $true
            $fsSommaire.Range("A1:I1").Interior.Color = 0x5C3A1A

            $fsDonnees = $classeur.Sheets.Add([System.Reflection.Missing]::Value, $fsSommaire)
            $fsDonnees.Name = "Donnees_SAP"
            $hdrsD = @("Ligne SAP","Article","Prix PDF (a coller)","Qte PDF (a coller)","Statut","No Commande SAP")
            for ($c = 0; $c -lt $hdrsD.Count; $c++) { $fsDonnees.Cells.Item(1, $c + 1) = $hdrsD[$c] }
            $fsDonnees.Range("A1:F1").Font.Bold = $true
            $fsDonnees.Range("A1:F1").Interior.Color = 0x6B1A4A

            # Supprimer feuilles superflues
            for ($k = $classeur.Sheets.Count; $k -ge 1; $k--) {
                $nomF = $classeur.Sheets.Item($k).Name
                if ($nomF -ne "Verification" -and $nomF -ne "Sommaire" -and $nomF -ne "Donnees_SAP") {
                    $classeur.Sheets.Item($k).Delete()
                }
            }
        }

        # --- Lignes Verification (triees: ECART, NON_TROUVE, OK) ---
        $ligneV = $fsVerif.Cells.Item($fsVerif.Rows.Count, 1).End(-4162).Row + 1
        $nbEcarts = 0; $nbNonTrouves = 0; $totalSAP = 0.0; $totalPDF = 0.0

        $tries = @($Resultats | Where-Object { $_.Statut -eq "ECART" }) +
                 @($Resultats | Where-Object { $_.Statut -eq "NON_TROUVE" }) +
                 @($Resultats | Where-Object { $_.Statut -eq "OK" })

        foreach ($r in $tries) {
            if ($r.Statut -eq "ECART") { $nbEcarts++ }
            if ($r.Statut -eq "NON_TROUVE") { $nbNonTrouves++ }
            $totalSAP += $r.SapPrice * $r.SapQty
            if ($r.PdfUnit -gt 0) { $totalPDF += $r.PdfUnit * $r.SapQty }

            $fsVerif.Cells.Item($ligneV, 1)  = (Get-Date)
            $fsVerif.Cells.Item($ligneV, 2)  = $Fournisseur
            $fsVerif.Cells.Item($ligneV, 3)  = $Sujet
            $fsVerif.Cells.Item($ligneV, 4)  = $r.SapLineNbr
            $fsVerif.Cells.Item($ligneV, 5)  = $r.SapArticle
            $fsVerif.Cells.Item($ligneV, 6)  = $r.SapCodeManuf
            $fsVerif.Cells.Item($ligneV, 7)  = $r.SapDesc
            $fsVerif.Cells.Item($ligneV, 8)  = $r.SapQty
            if ($r.PdfQty -gt 0) { $fsVerif.Cells.Item($ligneV, 9) = $r.PdfQty }
            if ($r.Statut -ne "NON_TROUVE") { $fsVerif.Cells.Item($ligneV, 10) = $r.DiffQty }
            $fsVerif.Cells.Item($ligneV, 11) = $r.SapPrice
            if ($r.PdfUnit -gt 0) { $fsVerif.Cells.Item($ligneV, 12) = $r.PdfUnit }
            if ($r.Statut -ne "NON_TROUVE") {
                $fsVerif.Cells.Item($ligneV, 13) = $r.DiffUnit
                $fsVerif.Cells.Item($ligneV, 14) = $r.DiffTotal
            }
            $fsVerif.Cells.Item($ligneV, 15) = $r.Methode
            if ($r.Confiance -gt 0) { $fsVerif.Cells.Item($ligneV, 16) = $r.Confiance }
            $fsVerif.Cells.Item($ligneV, 17) = $r.Statut

            $fsVerif.Range("K$ligneV`:N$ligneV").NumberFormat = "#,##0.0000"

            $couleur = switch ($r.Statut) {
                "ECART"      { 15001066 }  # rouge clair (BGR)
                "NON_TROUVE" { 14803425 }  # jaune clair
                default      { 15264488 }  # vert clair
            }
            $fsVerif.Range("A$ligneV`:Q$ligneV").Interior.Color = $couleur
            $ligneV++
        }
        $fsVerif.Columns.AutoFit() | Out-Null

        # --- Ligne Sommaire ---
        $ligneS = $fsSommaire.Cells.Item($fsSommaire.Rows.Count, 1).End(-4162).Row + 1
        $fsSommaire.Cells.Item($ligneS, 1) = (Get-Date)
        $fsSommaire.Cells.Item($ligneS, 2) = $Fournisseur
        $fsSommaire.Cells.Item($ligneS, 3) = $Sujet
        $fsSommaire.Cells.Item($ligneS, 4) = $StatutGlobal
        $fsSommaire.Cells.Item($ligneS, 5) = $nbEcarts
        $fsSommaire.Cells.Item($ligneS, 6) = $nbNonTrouves
        $fsSommaire.Cells.Item($ligneS, 7) = $totalSAP
        $fsSommaire.Cells.Item($ligneS, 8) = $totalPDF
        $fsSommaire.Cells.Item($ligneS, 9) = $Devise
        $couleurS = if ($StatutGlobal -eq "OK") { 15264488 } else { 15001066 }
        $fsSommaire.Range("A$ligneS`:I$ligneS").Interior.Color = $couleurS
        $fsSommaire.Columns.AutoFit() | Out-Null

        # --- Feuille Donnees_SAP (triee par ligne SAP) ---
        $ligneD = $fsDonnees.Cells.Item($fsDonnees.Rows.Count, 1).End(-4162).Row + 1
        $triesParLigne = $Resultats | Sort-Object SapLineNbr
        foreach ($r in $triesParLigne) {
            $fsDonnees.Cells.Item($ligneD, 1) = $r.SapLineNbr
            $fsDonnees.Cells.Item($ligneD, 2) = $r.SapArticle
            $fsDonnees.Cells.Item($ligneD, 3) = if ($r.PdfUnit -gt 0) { $r.PdfUnit } else { $r.SapPrice }
            $fsDonnees.Cells.Item($ligneD, 4) = if ($r.PdfQty -gt 0) { $r.PdfQty } else { $r.SapQty }
            $fsDonnees.Cells.Item($ligneD, 5) = $r.Statut
            $fsDonnees.Cells.Item($ligneD, 6) = $NumeroCommande
            $fsDonnees.Cells.Item($ligneD, 3).NumberFormat = "0.0000"
            if ($r.Statut -eq "ECART") { $fsDonnees.Range("A$ligneD`:F$ligneD").Interior.Color = 15001066 }
            $ligneD++
        }
        $fsDonnees.Columns.AutoFit() | Out-Null

        if ($fichierExistait) {
            $classeur.Save()
        } else {
            $classeur.SaveAs($FichierRapportExcel, 51)  # 51 = xlOpenXMLWorkbook
        }
        $classeur.Close($false)
        $excel.Quit()
    } catch {
        Write-JournalEntry "" "ERREUR_EXCEL" $_.Exception.Message
        if ($classeur) { try { $classeur.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
    } finally {
        if ($excel) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
        [System.GC]::Collect()
    }
}

# =====================================================================
# FONCTIONS - Apprentissage automatique du dictionnaire (fournisseur inconnu)
# =====================================================================

function Get-PropositionDictionnaire {
    param([string]$Base64PDF)

    $prompt = @"
Tu analyses un PDF de confirmation de commande d'un fournisseur INCONNU.
Determine le nom du fournisseur et la structure de ses colonnes.

Exemples du format de dictionnaire existant (pour que ta proposition soit dans le meme style):
* ASC: netUnit=colonne NET, qty=QUANTITY+B/O QTY
* Dahl Valve: netUnit=Unit Price, qty=Order Qty
* WIKA Instruments: code=colonne Item, qty=QtyUnit avant pcs, netUnit=Unit price

Identifie pour CE document:
- code: quelle colonne contient le code article du FOURNISSEUR
- qty: quelle colonne contient la quantite commandee
- netUnit: quelle colonne contient le prix unitaire net final
- devise: CAD ou USD

Reponds STRICTEMENT dans ce format, rien d'autre:
NOM|NomDuFournisseur
ENTREE|* NomDuFournisseur: netUnit=..., qty=..., code=...
Si tu n'es pas en mesure de determiner le format avec confiance, reponds uniquement: IMPOSSIBLE
"@

    $reponse = Invoke-ClaudeDocument $Base64PDF $prompt
    if ($reponse -match "IMPOSSIBLE") { return $null }

    $nom = ""; $entree = ""
    foreach ($ligne in ($reponse -split "`r`n|`n")) {
        $l = $ligne.Trim()
        if ($l.StartsWith("NOM|")) { $nom = $l.Substring(4) }
        if ($l.StartsWith("ENTREE|")) { $entree = $l.Substring(7) }
    }
    if ($entree -eq "") { return $null }
    return @{ Nom = $nom; Entree = $entree }
}

function Invoke-ProposerFournisseur {
    param([string]$CheminPDF)
    $b64 = ConvertTo-Base64File $CheminPDF
    if ([string]::IsNullOrEmpty($b64)) { return $false }

    $prop = Get-PropositionDictionnaire $b64
    if ($null -eq $prop) { return $false }

    $question = "Fournisseur inconnu detecte: $($prop.Nom)`n`nClaude propose d'ajouter cette regle au dictionnaire:`n`n$($prop.Entree)`n`nAjouter cette regle de facon permanente (Firebase)?"
    $rep = [System.Windows.Forms.MessageBox]::Show($question, "Nouveau fournisseur - proposition", "YesNo", "Question")

    if ($rep -eq "Yes") {
        $ok = Add-FournisseurAuDictionnaire $prop.Entree
        if ($ok) {
            [System.Windows.Forms.MessageBox]::Show("Regle ajoutee. Nouvelle tentative d'extraction en cours...", "OK", "OK", "Information") | Out-Null
        } else {
            [System.Windows.Forms.MessageBox]::Show("Echec de l'ecriture dans Firebase. Verifiez la connexion.", "Erreur", "OK", "Warning") | Out-Null
        }
        return $ok
    }
    return $false
}

# =====================================================================
# FONCTION - Orchestration complete de la comparaison
# =====================================================================

function Write-FirebaseEchec {
    param($MailConfirmation, [string]$RaisonEchec, [string]$NumeroBCRecherche = "", [string]$NomFournisseurDetecte = "", [string]$HistoriqueId = "")

    if ($HistoriqueId -ne "") {
        # Mise a jour d'une entree existante (re-tentative manuelle echouee)
        # -- on garde l'historique de l'essai sans creer de doublon
        Update-FirebaseChamp "gromec_vba/historique/$HistoriqueId" @{
            raisonEchec       = $RaisonEchec
            numeroBCRecherche = $NumeroBCRecherche
            aReessayer        = $false
            dateDernierEssai  = (Get-Date -Format "yyyy-MM-ddTHH:mm:ss")
        } | Out-Null
        return
    }

    $dateRecueNA = try { $MailConfirmation.ReceivedTime.ToString("yyyy-MM-ddTHH:mm:ss") } catch { (Get-Date -Format "yyyy-MM-ddTHH:mm:ss") }
    $entree = @{
        date            = $dateRecueNA
        fournisseur     = if ($NomFournisseurDetecte -ne "") { $NomFournisseurDetecte } else { (Get-AdresseSMTP $MailConfirmation) }
        sujet           = $MailConfirmation.Subject
        statut          = "NON_APPARIE"
        raisonEchec     = $RaisonEchec
        numeroBCRecherche = $NumeroBCRecherche
        entryID         = $MailConfirmation.EntryID
        storeID         = $MailConfirmation.Parent.StoreID
        articles        = @()
        aReessayer      = $false
        numeroBCManuel  = ""
        actionRequise   = $false
    }

    try {
        $url = "${FirebaseUrl}gromec_vba/historique.json"
        $jsonBody = $entree | ConvertTo-Json -Depth 10 -Compress
        Invoke-Firebase -Uri $url -Method Post -Body $jsonBody -ContentType "application/json; charset=utf-8" -TimeoutSec 15 | Out-Null
    } catch {
        # Echec silencieux -- le journal local CSV reste la source de verite principale
    }
}

function Test-BCDejaTraitee {
    param([string]$NumeroBC, [string]$SujetNouvel)
    if ([string]::IsNullOrEmpty($NumeroBC)) { return $false }
    try {
        $historique = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique.json?orderBy=%22numeroCommande%22&equalTo=%22$NumeroBC%22" -Method Get -TimeoutSec 10
        if ($null -ne $historique -and $historique.PSObject.Properties.Count -gt 0) {
            foreach ($cle in $historique.PSObject.Properties.Name) {
                if ($historique.$cle.statut -eq "OK") {
                    $sujetExistant = $historique.$cle.sujet -replace '^\[.*?\]\s*', ''
                    $sujetCompare = $SujetNouvel -replace '^\[.*?\]\s*', '' -replace '^(RE|FW|TR)\s*:\s*', ''
                    $sujetExistantClean = $sujetExistant -replace '^(RE|FW|TR)\s*:\s*', ''
                    if ($sujetCompare -eq $sujetExistantClean) { return $true }
                    Write-Log "INFO  BC $NumeroBC deja OK mais sujet different -- traitement autorise (existant: $sujetExistant / nouveau: $SujetNouvel)"
                }
            }
        }
    } catch {}
    return $false
}

function Get-LignesConfirmeesAnterieurement {
    <#
    Certains fournisseurs (ex: Masco) envoient plusieurs courriels distincts
    pour UNE seule commande -- une confirmation initiale, puis un ou des
    rapports d'ecarts/correctifs partiels ne couvrant que quelques lignes.
    Sans memoire entre courriels, chaque nouveau courriel partiel re-signale
    en NON_TROUVE toutes les lignes deja confirmees ailleurs, simplement
    parce qu'elles n'apparaissent pas dans CE PDF-ci.

    Retourne un hashtable [ArticleSAP -> dernier article OK connu] en
    parcourant tout l'historique Firebase pour ce BC, du plus ancien au plus
    recent (les plus recents ecrasent les plus anciens en cas de doublon).
    #>
    param([string]$NumeroBC)
    $map = @{}
    if ([string]::IsNullOrEmpty($NumeroBC)) { return $map }
    try {
        $historique = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique.json?orderBy=%22numeroCommande%22&equalTo=%22$NumeroBC%22" -Method Get -TimeoutSec 10
        if ($null -eq $historique -or $historique.PSObject.Properties.Count -eq 0) { return $map }

        $entrees = @($historique.PSObject.Properties.Name | ForEach-Object { $historique.$_ } |
            Sort-Object { try { [datetime]$_.date } catch { [datetime]::MinValue } })

        foreach ($entree in $entrees) {
            if ($null -eq $entree.articles) { continue }
            foreach ($art in $entree.articles) {
                if ($art.statut -eq "OK" -and $art.sapArticle) {
                    $map[[string]$art.sapArticle] = $art
                }
            }
        }
    } catch {}
    return $map
}

function Invoke-TraiterComparaison {
    # $BCFiltrePDF : distinct de $NumeroBCOverride. Rempli uniquement par la
    # boucle multi-BC ci-dessous, pour restreindre l'extraction PDF a un seul
    # bon de commande. Le chemin de re-tentative manuelle du dashboard ne le
    # fournit pas, et garde donc son comportement d'origine.
    param($Namespace, $MailConfirmation, [string]$NumeroBCOverride = "", [string]$HistoriqueId = "", [Nullable[bool]]$VerifierCorps = $null, [bool]$ForcerTraitement = $false, [string]$BCFiltrePDF = "")

    $sujet = $MailConfirmation.Subject
    $expediteur = (Get-AdresseSMTP $MailConfirmation)

    # Re-tentative manuelle (depuis le dashboard) : le classificateur QTYPE
    # n'a pas tourne, donc $Script:PoReviseRequis est $false par defaut.
    # On relance la classification pour recuperer QTYPE=ACTION_REQUISE.
    if ($HistoriqueId -ne "" -and -not $Script:PoReviseRequis) {
        try {
            $analyse = Invoke-ClassifierCourriel $MailConfirmation
            $Script:PoReviseRequis = $analyse.PoReviseRequis
        } catch {}
    }

    # Si l'appelant n'a pas precise explicitement le mode (ex: re-tentative
    # manuelle depuis le dashboard via Sync-ReessaisManuels), on se fie au
    # comportement appris pour cette adresse exacte -- par defaut PDF si
    # encore incertain, pour ne rien changer au comportement existant.
    if ($null -eq $VerifierCorps) {
        $VerifierCorps = (Get-StatutCorpsConnu $expediteur) -eq "CORPS"
    }

    # Si aucun PDF en piece jointe, forcer le mode CORPS (ex: BMI envoie
    # ses confirmations de prix directement en HTML sans PJ)
    $aPJPdfGlobal = $false
    foreach ($pj in $MailConfirmation.Attachments) {
        if ($pj.FileName -like "*.pdf") { $aPJPdfGlobal = $true; break }
    }
    if (-not $aPJPdfGlobal -and -not $VerifierCorps) {
        Write-Log "INFO  Aucun PDF en PJ -- basculement force en mode CORPS."
        $VerifierCorps = $true
    }

    if ($VerifierCorps) {
        # --- MODE CORPS: les ecarts sont dans le texte du courriel, pas dans
        # un PDF chiffre. Le PDF joint (s'il y en a un) n'est qu'une copie de
        # reference et n'est PAS utilise pour l'extraction des ecarts. ---

        $corpsMessage = $MailConfirmation.Body
        if ($corpsMessage.Length -gt 4000) { $corpsMessage = $corpsMessage.Substring(0, 4000) }

        $imagesCorps = Get-ImagesCorpsCourriel $MailConfirmation

        # --- Trouver le numero BC pour la recherche dans Envoyes -- calcule AVANT
        # l'extraction pour que le numero reel (souvent deja present dans le sujet)
        # s'affiche correctement dans le dashboard meme si l'extraction CORPS
        # echoue plus bas (sinon Write-FirebaseEchec recevait un numero vide,
        # laissant croire a tort qu'aucun BC n'etait present nulle part). ---
        if ($NumeroBCOverride -ne "") {
            $numeroBC = $NumeroBCOverride
        } else {
            $numeroBC = Get-NumeroBC "$sujet $($MailConfirmation.Body)"
        }

        $resFourn = Get-ItemsFournisseurDepuisCorps $corpsMessage $sujet $imagesCorps
        if ($resFourn.Erreur) {
            Write-JournalEntry $expediteur "ERREUR_EXTRACTION_CORPS" $resFourn.Erreur
            Write-FirebaseEchec $MailConfirmation "ERREUR_EXTRACTION_CORPS" $numeroBC "" $HistoriqueId
            return
        }
        $itemsFourn = @($resFourn.Items)
        $nomFourn = $resFourn.NomFournisseur
        $devise = $resFourn.Devise
        $bcGromec = $resFourn.BCGromec
        if ($numeroBC -eq "" -and $bcGromec -ne "") { $numeroBC = $bcGromec }

        if ($itemsFourn.Count -eq 0) {
            # Filet de securite : le classificateur peut se tromper de SOURCE
            # (ex: le corps dit juste "voir la confirmation ci-jointe" sans
            # detail -- observe avec DM Valve et Sinope). Si une PJ PDF existe,
            # on retente en mode PDF avant d'abandonner plutot que de conclure
            # a tort qu'il n'y a aucun ecart.
            $aPJPdf = $false
            foreach ($pj in $MailConfirmation.Attachments) {
                if ($pj.FileName -like "*.pdf") { $aPJPdf = $true; break }
            }
            if ($aPJPdf) {
                Write-Audit "Fallback CORPS -> PDF" "Mode CORPS n'a extrait aucun article du texte, nouvelle tentative en mode PDF (une PJ PDF est presente)."
                Write-Log "INFO  Mode CORPS sans article extrait -- nouvelle tentative en mode PDF."
                $VerifierCorps = $false
            } else {
                Write-JournalEntry $expediteur "AUCUN_ECART_DANS_CORPS" "Mode corps actif mais aucun article extrait du texte"
                Write-FirebaseEchec $MailConfirmation "AUCUN_ECART_DANS_CORPS" $numeroBC $nomFourn $HistoriqueId
                return
            }
        }

        # A partir d'ici, tout le reste du mode CORPS ne s'applique QUE si on y
        # est toujours (le bloc precedent peut avoir bascule $VerifierCorps a
        # $false pour retomber dans le mode PDF plus bas).
        if ($VerifierCorps) {

        # ACTION_REQUISE contourne ce garde-fou : un courriel qui demande une
        # action a Gromec signale par definition quelque chose de nouveau sur
        # ce BC, peu importe qu'une confirmation anterieure ait ete OK (ex:
        # rapport d'ecarts Masco recu apres une premiere confirmation reussie).
        if (-not $ForcerTraitement -and -not $HistoriqueId -and -not $Script:PoReviseRequis -and (Test-BCDejaTraitee $numeroBC $sujet)) {
            Write-Log "INFO  BC $numeroBC deja traitee avec succes -- courriel ignore."
            return
        }

        # Strategie : SAP DI API d'abord, fallback Outlook Envoyes + PDF si SAP echoue
        $resSAP = Get-ItemsCommandeSAP $numeroBC
        if ($null -ne $resSAP -and $null -eq $resSAP.Erreur -and @($resSAP.Items).Count -gt 0) {
            Write-Log "INFO  BC $numeroBC -- articles recuperes depuis SAP ($(@($resSAP.Items).Count) lignes)"
            $itemsSAP = @($resSAP.Items)
            $enteteSAP = $resSAP.Entete
        } else {
            if ($null -ne $resSAP -and $resSAP.Erreur) {
                Write-Log "WARN  SAP echoue pour BC=$numeroBC : $($resSAP.Erreur) -- fallback Outlook/PDF"
            } else {
                Write-Log "WARN  SAP indisponible pour BC=$numeroBC -- fallback Outlook/PDF"
            }
            $mailEnvoye = Find-CourrielEnvoyeCorrespondant $Namespace $MailConfirmation $numeroBC
            if ($null -eq $mailEnvoye) {
                $autresBC = @()
                if ($bcGromec -ne "" -and $bcGromec -ne $numeroBC) { $autresBC += $bcGromec }
                $tousBC = Get-TousNumerosBC "$sujet $($MailConfirmation.Body)"
                foreach ($bc in $tousBC) {
                    if ($bc -ne $numeroBC -and $autresBC -notcontains $bc) { $autresBC += $bc }
                }
                foreach ($bcAlt in $autresBC) {
                    Write-Log "INFO  BC $numeroBC introuvable dans Envoyes, tentative avec BC alternatif=$bcAlt"
                    $mailEnvoye = Find-CourrielEnvoyeCorrespondant $Namespace $MailConfirmation $bcAlt
                    if ($null -ne $mailEnvoye) { $numeroBC = $bcAlt; break }
                }
            }
            if ($null -eq $mailEnvoye) {
                Write-JournalEntry $expediteur "AUCUNE_COMMANDE_TROUVEE" "BC recherche: $numeroBC"
                Write-FirebaseEchec $MailConfirmation "AUCUNE_COMMANDE_TROUVEE" $numeroBC $nomFourn $HistoriqueId
                return
            }
            $cheminCommande = Save-PremierePDF $mailEnvoye
            if ($cheminCommande -eq "") {
                Write-JournalEntry $expediteur "PIECE_JOINTE_PDF_MANQUANTE" "PDF commande Gromec introuvable"
                Write-FirebaseEchec $MailConfirmation "PIECE_JOINTE_PDF_MANQUANTE_COMMANDE" $numeroBC $nomFourn $HistoriqueId
                return
            }
            $resSAP = Get-ItemsCommandeGromec $cheminCommande $numeroBC
            $itemsSAP = @($resSAP.Items)
            $enteteSAP = $resSAP.Entete
            Remove-Item $cheminCommande -Force -ErrorAction SilentlyContinue
        }

        # Detection independante d'une date de livraison confirmee (best-effort,
        # ne bloque jamais le traitement principal, meme en cas d'echec).
        # ACTION_REQUISE exclu : le fournisseur demande une action a Gromec,
        # rien n'est encore vraiment confirme de son cote.
        try {
            if (-not $Script:PoReviseRequis) {
                $dateLivrConf = Get-DateLivraisonConfirmeeParFournisseur $MailConfirmation
                if ($dateLivrConf) {
                    Set-DateLivraisonConfirmee -NumeroBC $numeroBC -Date $dateLivrConf -Source "confirmation" -Expediteur $expediteur -Sujet $sujet
                }
            }
        } catch {
            Write-Log "WARN  Detection date de livraison (confirmation) BC ${numeroBC} : $($_.Exception.Message)"
        }

        if ($itemsSAP.Count -eq 0) {
            Write-JournalEntry $expediteur "ARTICLES_NON_EXTRAITS" "Fourn(corps):$($itemsFourn.Count) SAP:$($itemsSAP.Count)"
            Write-FirebaseEchec $MailConfirmation "ARTICLES_NON_EXTRAITS" $numeroBC $nomFourn $HistoriqueId
            return
        }

        # Completer Qty/NetUnit manquants (0) avec les valeurs du PO Gromec --
        # le fournisseur, en mode corps, ne corrige souvent qu'UN seul des
        # deux champs (juste le prix, ou juste la quantite) sur une ligne.
        # Sans ce remplissage, un champ a 0 creerait un faux ecart.
        $itemsFournRempli = @()
        $codesMentionnes = @{}
        foreach ($itemFourn in $itemsFourn) {
            $sapCorrespondant = $itemsSAP | Where-Object {
                $_.CodeManuf -ne "" -and $itemFourn.Code -ne "" -and
                $_.CodeManuf.ToUpper() -eq $itemFourn.Code.ToUpper()
            } | Select-Object -First 1
            if ($null -eq $sapCorrespondant -and $itemFourn.Code -ne "") {
                $nCode = Format-CodeNormalise $itemFourn.Code
                $sapCorrespondant = $itemsSAP | Where-Object {
                    (Format-CodeNormalise $_.CodeManuf) -eq $nCode -and $nCode.Length -ge 4
                } | Select-Object -First 1
            }
            # Fallback: le fournisseur ne donne aucun code, seulement un numero
            # de ligne du PO original (ex: "Ligne 1 vendue en caisse de 4X") --
            # utiliser la position dans le PO Gromec (meme numerotation que
            # celle vue par le fournisseur).
            if ($null -eq $sapCorrespondant -and $itemFourn.Code -eq "" -and $itemFourn.LineNbr -gt 0) {
                $sapCorrespondant = $itemsSAP | Where-Object { $_.LineNbr -eq $itemFourn.LineNbr } | Select-Object -First 1
            }
            if ($sapCorrespondant) {
                if ($itemFourn.Code -eq "") { $itemFourn.Code = $sapCorrespondant.CodeManuf }
                if ($itemFourn.CaisseSize -gt 0) {
                    # Vente par multiple d'emballage -- arrondir la quantite
                    # d'origine au multiple superieur le plus proche.
                    $itemFourn.Qty = [int]([math]::Ceiling($sapCorrespondant.Qty / $itemFourn.CaisseSize) * $itemFourn.CaisseSize)
                } elseif ($itemFourn.Qty -eq 0) {
                    $itemFourn.Qty = $sapCorrespondant.Qty
                }
                if ($itemFourn.NetUnit -eq 0) { $itemFourn.NetUnit = $sapCorrespondant.Price }
                $codesMentionnes[(Format-CodeNormalise $sapCorrespondant.CodeManuf)] = $true
            }
            $itemsFournRempli += $itemFourn
        }

        # Pour les lignes du PO que le fournisseur n'a PAS commentees dans le
        # corps (silence = pas d'ecart), on ajoute une "confirmation" synthetique
        # avec les valeurs SAP d'origine telles quelles. Find-TousLesMatches va
        # alors les matcher en statut OK automatiquement (diff = 0). Sans ca,
        # ces lignes seraient absentes de $Resultats et donc de Firebase -- ce
        # qui decale les boutons "Copier prix/quantites vers SAP" du dashboard,
        # qui s'attendent a UNE valeur par ligne du PO complet, dans l'ordre.
        foreach ($sap in $itemsSAP) {
            $nCodeSap = Format-CodeNormalise $sap.CodeManuf
            if (-not $codesMentionnes.ContainsKey($nCodeSap)) {
                $itemsFournRempli += [PSCustomObject]@{
                    LineNbr = 0
                    Code    = $sap.CodeManuf
                    Qty     = $sap.Qty
                    NetUnit = $sap.Price
                    RawLine = "(non mentionne dans le corps -- valeur SAP d'origine)"
                }
            }
        }
        $itemsFourn = $itemsFournRempli

        # Apprentissage base sur le RESULTAT REEL (extraction reussie), pas
        # sur le jugement de Claude seul -- corrige aussi le mode appris quand
        # Claude etait confiant mais dans le mauvais mode (ex: DM Valve,
        # Sinope), sans attendre le popup "Claude incertain" qui ne se
        # declenche jamais dans ce cas. S'applique a tout traitement reussi,
        # y compris une reclassification manuelle (-Force).
        Set-ReponseCorps $expediteur $true

        } # fin du bloc "if ($VerifierCorps)" interne (fallback CORPS->PDF)
    }

    if (-not $VerifierCorps) {
        # --- MODE PDF (comportement original, inchange) ---

        $cheminConfirmation = Save-PDFConfirmationFournisseur $MailConfirmation
        Write-Audit "Mode de traitement" "MODE PDF (VerifierCorps=$false)`nPJ choisie comme confirmation: $cheminConfirmation"
        if ($cheminConfirmation -eq "") {
            Write-JournalEntry $expediteur "PIECE_JOINTE_PDF_MANQUANTE" "PDF confirmation introuvable"
            Write-FirebaseEchec $MailConfirmation "PIECE_JOINTE_PDF_MANQUANTE_CONFIRMATION" "" "" $HistoriqueId
            return
        }

        # --- PDF contenant plusieurs accuses de reception (ex: Aalberts) ---
        # Certains fournisseurs collent plusieurs accuses dans un seul PDF,
        # un par bon de commande. L'extraction ne sait traiter qu'un BC a la
        # fois : on relance donc le traitement complet une fois par BC, ce qui
        # produit une entree Firebase (et une pastille) par commande.
        # La boucle ne s'arme que sur l'appel initial : les appels relances
        # fournissent $NumeroBCOverride, ce qui exclut toute recursion infinie.
        # Elle ne s'arme pas non plus sur une re-tentative du dashboard
        # ($HistoriqueId rempli), qui vise une entree Firebase precise et
        # deja existante : la scinder laisserait cette entree orpheline.
        if ($NumeroBCOverride -eq "" -and $HistoriqueId -eq "" -and (Test-FournisseurPdfMultiBC $expediteur)) {
            $bcsPdf = @(Get-NumerosBCDansPDF $cheminConfirmation)
            if ($bcsPdf.Count -gt 1) {
                Write-Log "INFO  PDF multi-BC detecte ($($bcsPdf -join ', ')) -- traitement separe par commande."
                Write-Audit "PDF multi-BC" "Expediteur: $expediteur`nBC detectes: $($bcsPdf -join ', ')"
                Remove-Item $cheminConfirmation -Force -ErrorAction SilentlyContinue
                foreach ($bcPdf in $bcsPdf) {
                    try {
                        Invoke-TraiterComparaison $Namespace $MailConfirmation $bcPdf "" -VerifierCorps $false -ForcerTraitement $ForcerTraitement -BCFiltrePDF $bcPdf
                    } catch {
                        Write-Log "ERREUR Traitement BC $bcPdf (PDF multi-BC) : $($_.Exception.Message)"
                    }
                }
                return
            }
        }

        # --- Extraction fournisseur (1ere tentative) ---
        $resFourn = Get-ItemsFournisseur $cheminConfirmation "" $BCFiltrePDF
        $itemsFourn = @($resFourn.Items)
        $nomFourn = $resFourn.NomFournisseur
        $devise = $resFourn.Devise
        $bcGromec = $resFourn.BCGromec

        # --- Apprentissage automatique si fournisseur inconnu ---
        if ($itemsFourn.Count -eq 0) {
            $ajoute = Invoke-ProposerFournisseur $cheminConfirmation
            if ($ajoute) {
                $resFourn = Get-ItemsFournisseur $cheminConfirmation "" $BCFiltrePDF
                $itemsFourn = @($resFourn.Items)
                $nomFourn = $resFourn.NomFournisseur
                $devise = $resFourn.Devise
                $bcGromec = $resFourn.BCGromec
            }
        }

        # --- Trouver le numero BC pour la recherche dans Envoyes ---
        # Si un numero a ete fourni manuellement (re-tentative depuis le dashboard),
        # il a priorite absolue sur la detection automatique
        if ($NumeroBCOverride -ne "") {
            $numeroBC = $NumeroBCOverride
            $origineNumeroBC = "fourni manuellement (override)"
        } else {
            $numeroBC = Get-NumeroBC "$sujet $($MailConfirmation.Body)"
            $origineNumeroBC = "extrait du sujet/corps du courriel"
            if ($numeroBC -eq "" -and $bcGromec -ne "") { $numeroBC = $bcGromec; $origineNumeroBC = "extrait du PDF (BCGromec)" }
        }
        Write-Audit "Numero de BC determine" "BC=$numeroBC ($origineNumeroBC)`nFournisseur detecte par extraction PDF: $nomFourn"

        # ACTION_REQUISE contourne ce garde-fou : un courriel qui demande une
        # action a Gromec signale par definition quelque chose de nouveau sur
        # ce BC, peu importe qu'une confirmation anterieure ait ete OK (ex:
        # rapport d'ecarts Masco recu apres une premiere confirmation reussie).
        if (-not $ForcerTraitement -and -not $HistoriqueId -and -not $Script:PoReviseRequis -and (Test-BCDejaTraitee $numeroBC $sujet)) {
            Write-Log "INFO  BC $numeroBC deja traitee avec succes -- courriel ignore."
            Remove-Item $cheminConfirmation -Force -ErrorAction SilentlyContinue
            return
        }

        # Strategie : SAP DI API d'abord, fallback Outlook Envoyes + PDF si SAP echoue
        $resSAP = Get-ItemsCommandeSAP $numeroBC
        if ($null -ne $resSAP -and $null -eq $resSAP.Erreur -and @($resSAP.Items).Count -gt 0) {
            Write-Log "INFO  BC $numeroBC -- articles recuperes depuis SAP ($(@($resSAP.Items).Count) lignes)"
            $itemsSAP = @($resSAP.Items)
            $enteteSAP = $resSAP.Entete
        } else {
            if ($null -ne $resSAP -and $resSAP.Erreur) {
                Write-Log "WARN  SAP echoue pour BC=$numeroBC : $($resSAP.Erreur) -- fallback Outlook/PDF"
            } else {
                Write-Log "WARN  SAP indisponible pour BC=$numeroBC -- fallback Outlook/PDF"
            }
            $mailEnvoye = Find-CourrielEnvoyeCorrespondant $Namespace $MailConfirmation $numeroBC
            if ($null -eq $mailEnvoye) {
                $autresBC = @()
                if ($bcGromec -ne "" -and $bcGromec -ne $numeroBC) { $autresBC += $bcGromec }
                $tousBC = Get-TousNumerosBC "$sujet $($MailConfirmation.Body)"
                foreach ($bc in $tousBC) {
                    if ($bc -ne $numeroBC -and $autresBC -notcontains $bc) { $autresBC += $bc }
                }
                foreach ($bcAlt in $autresBC) {
                    Write-Log "INFO  BC $numeroBC introuvable dans Envoyes, tentative avec BC alternatif=$bcAlt"
                    $mailEnvoye = Find-CourrielEnvoyeCorrespondant $Namespace $MailConfirmation $bcAlt
                    if ($null -ne $mailEnvoye) { $numeroBC = $bcAlt; break }
                }
            }
            if ($null -eq $mailEnvoye) {
                Write-JournalEntry $expediteur "AUCUNE_COMMANDE_TROUVEE" "BC recherche: $numeroBC"
                Write-FirebaseEchec $MailConfirmation "AUCUNE_COMMANDE_TROUVEE" $numeroBC $nomFourn $HistoriqueId
                Remove-Item $cheminConfirmation -Force -ErrorAction SilentlyContinue
                return
            }
            $cheminCommande = Save-PremierePDF $mailEnvoye
            if ($cheminCommande -eq "") {
                Write-JournalEntry $expediteur "PIECE_JOINTE_PDF_MANQUANTE" "PDF commande Gromec introuvable"
                Write-FirebaseEchec $MailConfirmation "PIECE_JOINTE_PDF_MANQUANTE_COMMANDE" $numeroBC $nomFourn $HistoriqueId
                Remove-Item $cheminConfirmation -Force -ErrorAction SilentlyContinue
                return
            }
            # Detection PDF identique
            $hashConfirmation = (Get-FileHash -Path $cheminConfirmation -Algorithm SHA256).Hash
            $hashCommande = (Get-FileHash -Path $cheminCommande -Algorithm SHA256).Hash
            if ($hashConfirmation -eq $hashCommande) {
                Write-Audit "Detection PDF identique au PO envoye" "SHA256 identique entre la PJ du fournisseur et notre PO envoye -- le fournisseur a renvoye notre fichier tel quel, ce n'est pas une confirmation. Traitement abandonne."
                Write-JournalEntry $expediteur "PDF_IDENTIQUE_AU_PO_ENVOYE" "Le fournisseur a renvoye notre propre PDF sans annotation"
                Write-FirebaseEchec $MailConfirmation "PDF_IDENTIQUE_AU_PO_ENVOYE" $numeroBC $nomFourn $HistoriqueId
                Remove-Item $cheminConfirmation -Force -ErrorAction SilentlyContinue
                Remove-Item $cheminCommande -Force -ErrorAction SilentlyContinue
                return
            }
            $resSAP = Get-ItemsCommandeGromec $cheminCommande $numeroBC
            $itemsSAP = @($resSAP.Items)
            $enteteSAP = $resSAP.Entete
            Remove-Item $cheminCommande -Force -ErrorAction SilentlyContinue
        }

        Remove-Item $cheminConfirmation -Force -ErrorAction SilentlyContinue

        # Detection independante d'une date de livraison confirmee (best-effort,
        # ne bloque jamais le traitement principal, meme en cas d'echec).
        # ACTION_REQUISE exclu : le fournisseur demande une action a Gromec,
        # rien n'est encore vraiment confirme de son cote.
        try {
            if (-not $Script:PoReviseRequis) {
                $dateLivrConf = Get-DateLivraisonConfirmeeParFournisseur $MailConfirmation
                if ($dateLivrConf) {
                    Set-DateLivraisonConfirmee -NumeroBC $numeroBC -Date $dateLivrConf -Source "confirmation" -Expediteur $expediteur -Sujet $sujet
                }
            }
        } catch {
            Write-Log "WARN  Detection date de livraison (confirmation) BC ${numeroBC} : $($_.Exception.Message)"
        }

        if ($itemsFourn.Count -eq 0 -or $itemsSAP.Count -eq 0) {
            Write-JournalEntry $expediteur "ARTICLES_NON_EXTRAITS" "Fourn:$($itemsFourn.Count) SAP:$($itemsSAP.Count)"
            Write-FirebaseEchec $MailConfirmation "ARTICLES_NON_EXTRAITS" $numeroBC $nomFourn $HistoriqueId
            return
        }

        # Apprentissage base sur le RESULTAT REEL (extraction PDF reussie) --
        # voir commentaire equivalent en mode CORPS plus haut.
        Set-ReponseCorps $expediteur $false

        # --- Report des lignes deja confirmees OK dans un courriel PRECEDENT pour
        # ce meme BC (fournisseurs qui envoient plusieurs courriels par commande,
        # ex: Masco -- confirmation initiale puis rapport d'ecarts partiel). Sans
        # ca, les lignes absentes de CE PDF-ci (parce que deja reglees ailleurs)
        # seraient re-signalees a tort en NON_TROUVE.
        $lignesConfirmeesAnt = Get-LignesConfirmeesAnterieurement $numeroBC
        if ($lignesConfirmeesAnt.Count -gt 0) {
            $articlesPresents = @{}
            foreach ($f in $itemsFourn) {
                $sapCorr = $itemsSAP | Where-Object {
                    $_.CodeManuf -ne "" -and $f.Code -ne "" -and $_.CodeManuf.ToUpper() -eq $f.Code.ToUpper()
                } | Select-Object -First 1
                if ($sapCorr) { $articlesPresents[[string]$sapCorr.Article] = $true }
            }
            $nbHerites = 0
            foreach ($sapItem in $itemsSAP) {
                $articleSap = [string]$sapItem.Article
                if ($articlesPresents.ContainsKey($articleSap)) { continue }
                if (-not $lignesConfirmeesAnt.ContainsKey($articleSap)) { continue }
                $art = $lignesConfirmeesAnt[$articleSap]
                $itemsFourn += [PSCustomObject]@{
                    LineNbr = $sapItem.LineNbr
                    Code    = $art.pdfCode
                    Qty     = [double]$art.pdfQty
                    NetUnit = [double]$art.pdfPrix
                    RawLine = "(confirme dans un courriel precedent pour ce BC -- reporte automatiquement)"
                }
                $nbHerites++
            }
            if ($nbHerites -gt 0) {
                Write-Audit "Report de lignes deja confirmees" "$nbHerites ligne(s) du BC $numeroBC deja confirmees OK dans un courriel anterieur, reportees pour eviter un faux NON_TROUVE."
            }
        }
    }

    # --- Matching (commun aux deux modes) ---
    $devisesSap = @($itemsSAP | ForEach-Object { [string]$_.Currency } | Where-Object { $_ -match '^[A-Z]{3}$' } | Select-Object -Unique)
    if ($devisesSap.Count -gt 0 -and -not [string]::IsNullOrEmpty($devise) -and $devisesSap -notcontains $devise) {
        Write-Log "AVERT BC $numeroBC -- devise fournisseur ($devise) differente de la devise du PO SAP ($($devisesSap -join ',')) : les ecarts de prix peuvent etre dus a la conversion."
    }
    $resultats = Find-TousLesMatches $itemsSAP $itemsFourn

    # Tri par numero de ligne SAP -- respecte l'ordre original du PO envoye.
    # Important pour les boutons "Copier prix/quantites vers SAP" du dashboard,
    # qui collent une valeur par ligne dans l'ordre attendu par SAP. En mode
    # PDF c'est deja l'ordre naturel (no-op); en mode corps, les lignes
    # completees automatiquement (non mentionnees par le fournisseur) doivent
    # se remettre a leur place plutot que de rester a la fin.
    $resultats = @($resultats | Sort-Object SapLineNbr)

    $nbEcarts = ($resultats | Where-Object { $_.Statut -eq "ECART" }).Count
    $nbNonTrouves = ($resultats | Where-Object { $_.Statut -eq "NON_TROUVE" }).Count
    $nbOK = ($resultats | Where-Object { $_.Statut -eq "OK" }).Count
    $estPartiel = ($itemsFourn.Count -lt $itemsSAP.Count)
    if ($estPartiel) {
        $estOK = ($nbEcarts -eq 0 -and $nbOK -gt 0)
    } else {
        $estOK = ($nbEcarts -eq 0 -and $nbNonTrouves -eq 0)
    }

    if (-not $estOK -and $numeroBC -ne "") {
        $fichierCache = Join-Path $DossierCachePO "$numeroBC.json"
        if (Test-Path $fichierCache) {
            Remove-Item $fichierCache -Force -ErrorAction SilentlyContinue
            Write-Log "INFO  Cache PO $numeroBC invalide (ecarts detectes)."
        }
    }

    $catStatut = if ($nbNonTrouves -gt 0 -and $nbEcarts -eq 0) { "NON_TROUVE" } else { "" }
    Set-CategorieConfirmation $MailConfirmation $estOK -Statut $catStatut
    $statutLabel = if ($estOK -and $estPartiel) { "OK_PARTIEL" } elseif ($estOK) { "OK" } else { "ECART" }
    Write-JournalEntry $expediteur $statutLabel "Ecarts:$nbEcarts NonTrouves:$nbNonTrouves OK:$nbOK Partiel:$estPartiel"

    if ($Script:AuditMode) {
        $tableau = ($resultats | ForEach-Object {
            "  Ligne $($_.SapLineNbr) [$($_.Statut)] Code=$($_.SapCodeManuf) | SAP: qty=$($_.SapQty) prix=$($_.SapPrice) | PDF: code=$($_.PdfCode) qty=$($_.PdfQty) prix=$($_.PdfUnit) | diffQty=$($_.DiffQty) diffUnit=$($_.DiffUnit)"
        }) -join "`n"
        Write-Audit "Resultat final de la comparaison" "BC=$numeroBC Fournisseur=$nomFourn Statut=$statutLabel`nArticles SAP=$($itemsSAP.Count) Articles PDF/fournisseur=$($itemsFourn.Count)`nEcarts=$nbEcarts NonTrouves=$nbNonTrouves OK=$nbOK Partiel=$estPartiel`n$tableau"
    }

    Write-RapportExcel $nomFourn $sujet $statutLabel $resultats $devise $numeroBC
    $modeStr = if ($VerifierCorps) { "CORPS" } else { "PDF" }
    $dateRecue = try { $MailConfirmation.ReceivedTime } catch { [datetime]::MinValue }
    Write-FirebaseHistorique $nomFourn $sujet $statutLabel $resultats $devise $numeroBC $MailConfirmation.EntryID $MailConfirmation.Parent.StoreID $HistoriqueId $enteteSAP -ModeAnalyse $modeStr -DateReception $dateRecue

    Save-CopieConfirmation $MailConfirmation $numeroBC $sujet
}

function Save-CopieConfirmation {
    param($MailItem, [string]$NumeroBC, [string]$Sujet)
    if ([string]::IsNullOrEmpty($NumeroBC)) { return }
    try {
        $annee = (Get-Date).ToString("yyyy")
        $dossier = "P:\CONFIRMATION DE COMMANDE FOURNISSEUR\$annee\$NumeroBC"
        if (-not (Test-Path $dossier)) {
            New-Item -Path $dossier -ItemType Directory -Force | Out-Null
        }
        $nbSauv = 0
        foreach ($pj in $MailItem.Attachments) {
            if ($pj.FileName -like "*.pdf") {
                $nomPJ = $pj.FileName -replace '[\\/:*?"<>|]', '_'
                $chemin = Join-Path $dossier $nomPJ
                if (-not (Test-Path $chemin)) {
                    $pj.SaveAsFile($chemin)
                    $nbSauv++
                }
            }
        }
        $sujetClean = if ($Sujet) { $Sujet } else { "Confirmation" }
        $sujetClean = ($sujetClean -replace '[\\/:*?"<>|]', '_')
        if ($sujetClean.Length -gt 80) { $sujetClean = $sujetClean.Substring(0, 80) }
        $cheminHtml = Join-Path $dossier "$sujetClean.html"
        if (-not (Test-Path $cheminHtml)) {
            $expediteur = try { $MailItem.SenderName } catch { "" }
            $destinataires = try { $MailItem.To } catch { "" }
            $dateEmail = try { $MailItem.ReceivedTime.ToString("yyyy-MM-dd HH:mm") } catch { "" }
            $entete = "<div style='background:#f0f0f0;padding:10px;margin-bottom:10px;font-family:Calibri,sans-serif;font-size:13px;border-bottom:2px solid #ccc;'>" +
                "<b>De:</b> $expediteur<br><b>A:</b> $destinataires<br><b>Date:</b> $dateEmail<br><b>Objet:</b> $($MailItem.Subject)</div>"
            $html = "<html><head><meta charset='utf-8'><title>$($MailItem.Subject)</title></head><body>$entete$($MailItem.HTMLBody)</body></html>"
            [System.IO.File]::WriteAllText($cheminHtml, [string]$html, [System.Text.Encoding]::UTF8)
            $nbSauv++
        }
        if ($nbSauv -gt 0) {
            Write-Log "INFO  $nbSauv fichier(s) sauvegarde(s) dans $dossier"
        }

        # Sauvegarder tous les emails lies a ce BC en .msg
        Save-EmailsLiesBC $MailItem $NumeroBC $dossier
    } catch {
        Write-Log "WARN  Impossible de sauvegarder la copie confirmation : $($_.Exception.Message)"
    }
}

function Save-SiContientBC {
    param($MailItem)
    try {
        $texte = "$($MailItem.Subject) $($MailItem.Body)"
        $bcMatches = [regex]::Matches($texte, '\b(9\d{6})\b')
        if ($bcMatches.Count -eq 0) { return }
        $bcTrouves = @($bcMatches | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
        $annee = (Get-Date).ToString("yyyy")
        foreach ($bc in $bcTrouves) {
            $dossier = "P:\CONFIRMATION DE COMMANDE FOURNISSEUR\$annee\$bc"
            if (-not (Test-Path $dossier)) {
                New-Item -Path $dossier -ItemType Directory -Force | Out-Null
            }
            # Sauvegarder les PDF en PJ
            $nbSauv = 0
            foreach ($pj in $MailItem.Attachments) {
                if ($pj.FileName -like "*.pdf") {
                    $nomPJ = $pj.FileName -replace '[\\/:*?"<>|]', '_'
                    $chemin = Join-Path $dossier $nomPJ
                    if (-not (Test-Path $chemin)) {
                        $pj.SaveAsFile($chemin)
                        $nbSauv++
                    }
                }
            }
            # Sauvegarder en .html (pas de SaveAs qui declenche l'alerte securite Outlook)
            $sujetClean = ($MailItem.Subject -replace '[\\/:*?"<>|]', '_')
            if ($sujetClean.Length -gt 80) { $sujetClean = $sujetClean.Substring(0, 80) }
            $cheminHtml = Join-Path $dossier "$sujetClean.html"
            if (-not (Test-Path $cheminHtml)) {
                $expediteur = try { $MailItem.SenderName } catch { "" }
                $destinataires = try { $MailItem.To } catch { "" }
                $dateEmail = try { $MailItem.ReceivedTime.ToString("yyyy-MM-dd HH:mm") } catch { "" }
                $entete = "<div style='background:#f0f0f0;padding:10px;margin-bottom:10px;font-family:Calibri,sans-serif;font-size:13px;border-bottom:2px solid #ccc;'>" +
                    "<b>De:</b> $expediteur<br><b>A:</b> $destinataires<br><b>Date:</b> $dateEmail<br><b>Objet:</b> $($MailItem.Subject)</div>"
                $html = "<html><head><meta charset='utf-8'><title>$($MailItem.Subject)</title></head><body>$entete$($MailItem.HTMLBody)</body></html>"
                [System.IO.File]::WriteAllText($cheminHtml, [string]$html, [System.Text.Encoding]::UTF8)
                $nbSauv++
            }
            if ($nbSauv -gt 0) {
                Write-Log "INFO  BC $bc : $nbSauv fichier(s) sauvegarde(s) dans $dossier (non-confirmation)"
            }
        }
    } catch {
        Write-Log "WARN  Save-SiContientBC : $($_.Exception.Message)"
    }
}

function Save-EmailsLiesBC {
    param($MailConfirmation, [string]$NumeroBC, [string]$Dossier)
    try {
        $outlook = $MailConfirmation.Application
        $ns = $outlook.GetNamespace("MAPI")
        $limiteDate = (Get-Date).AddDays(-$JoursRecherche)
        $limiteDateStr = $limiteDate.ToString("MM/dd/yyyy HH:mm")
        $nbSauv = 0

        $dossiers = @()
        try { $dossiers += $ns.GetDefaultFolder(6) } catch {}   # Inbox
        try { $dossiers += $ns.GetDefaultFolder(5) } catch {}   # Sent

        foreach ($folder in $dossiers) {
            try {
                $items = $folder.Items.Restrict("[ReceivedTime] >= '$limiteDateStr' OR [SentOn] >= '$limiteDateStr'")
            } catch { continue }
            foreach ($item in $items) {
                if ($item.Class -ne 43) { continue }
                if ($item.Subject -notlike "*$NumeroBC*") { continue }
                $sujetClean = ($item.Subject -replace '[\\/:*?"<>|]', '_')
                if ($sujetClean.Length -gt 80) { $sujetClean = $sujetClean.Substring(0, 80) }
                $dateStr = try { $item.ReceivedTime.ToString("yyyy-MM-dd_HHmm") } catch { $item.SentOn.ToString("yyyy-MM-dd_HHmm") }
                $nomFichier = "${dateStr}_${sujetClean}.html"
                $chemin = Join-Path $Dossier $nomFichier
                if (-not (Test-Path $chemin)) {
                    $expediteur = try { $item.SenderName } catch { "" }
                    $destinataires = try { $item.To } catch { "" }
                    $dateEmail = try { $item.ReceivedTime.ToString("yyyy-MM-dd HH:mm") } catch { try { $item.SentOn.ToString("yyyy-MM-dd HH:mm") } catch { "" } }
                    $entete = "<div style='background:#f0f0f0;padding:10px;margin-bottom:10px;font-family:Calibri,sans-serif;font-size:13px;border-bottom:2px solid #ccc;'>" +
                        "<b>De:</b> $expediteur<br><b>A:</b> $destinataires<br><b>Date:</b> $dateEmail<br><b>Objet:</b> $($item.Subject)</div>"
                    $html = "<html><head><meta charset='utf-8'><title>$($item.Subject)</title></head><body>$entete$($item.HTMLBody)</body></html>"
                    [System.IO.File]::WriteAllText($chemin, [string]$html, [System.Text.Encoding]::UTF8)
                    $nbSauv++
                    foreach ($pj in $item.Attachments) {
                        if ($pj.FileName -like "*.pdf") {
                            $nomPJ = $pj.FileName -replace '[\\/:*?"<>|]', '_'
                            $cheminPJ = Join-Path $Dossier $nomPJ
                            if (-not (Test-Path $cheminPJ)) { $pj.SaveAsFile($cheminPJ) }
                        }
                    }
                }
            }
        }
        if ($nbSauv -gt 0) {
            Write-Log "INFO  $nbSauv email(s) sauvegarde(s) dans $Dossier"
        }
    } catch {
        Write-Log "WARN  Impossible de sauvegarder les emails lies au BC : $($_.Exception.Message)"
    }
}

# =====================================================================
# FONCTION - Traitement d'un nouveau courriel (classification + apprentissage)
# =====================================================================

function Get-AdresseSMTP {
    param($MailItem)
    # Pour les courriels internes (meme organisation Exchange), Outlook
    # retourne souvent SenderEmailAddress au format Exchange legacyDN
    # (/O=EXCHANGELABS/OU=.../CN=RECIPIENTS/CN=xxxxx) plutot que l'adresse
    # SMTP normale -- ce qui fait echouer la comparaison "*@gromec.com" et
    # laisse passer des courriels internes dans l'analyse. On resout ici
    # la vraie adresse SMTP via PropertyAccessor quand le type est "EX".
    try {
        if ($MailItem.SenderEmailType -eq "EX") {
            $PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
            $smtp = $MailItem.Sender.PropertyAccessor.GetProperty($PR_SMTP_ADDRESS)
            if (-not [string]::IsNullOrEmpty($smtp)) { return $smtp }
        }
    } catch {}
    return $MailItem.SenderEmailAddress
}

function Test-DomaineExclu {
    param([string]$Adresse)
    # Toujours exclure les courriels internes Gromec
    if ($Adresse -like "*@gromec.com") { return $true }
    $domaine = ($Adresse -split "@")[-1].ToLower().Trim()
    # Verifier la liste Firebase (chargee au demarrage)
    if ($Script:DomainesExclusFB -contains $domaine) { return $true }
    # Verifier le fichier local domaines_exclus.csv
    $fichierExclus = Join-Path $DataFolder "domaines_exclus.csv"
    if (-not (Test-Path $fichierExclus)) { return $false }
    foreach ($ligne in Get-Content $fichierExclus) {
        if ($ligne.Trim().ToLower() -eq $domaine) { return $true }
    }
    return $false
}

function Add-DomaineExclu {
    param([string]$Adresse)
    $fichierExclus = Join-Path $DataFolder "domaines_exclus.csv"
    $domaine = ($Adresse -split "@")[-1].ToLower().Trim()
    $existants = @()
    if (Test-Path $fichierExclus) { $existants = Get-Content $fichierExclus | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ -ne "" } }
    if ($existants -notcontains $domaine) {
        Add-Content -Path $fichierExclus -Value $domaine -Encoding UTF8
    }
    return $domaine
}

function Invoke-ClassifierCourriel {
    param($MailItem)

    $adresseExp = (Get-AdresseSMTP $MailItem)
    $correctionsClassif = Get-CorrectionsUtilisateur

    # Filtre rapide -- domaines exclus et @gromec.com
    if (Test-DomaineExclu $adresseExp) {
        return @{ EstConfirmation = $false; Confiance = 1.0; VerifierCorps = $false; TexteBrut = "DOMAINE EXCLU"; Exclu = $true }
    }

    # Filtre rapide -- message tres court sans chiffres = accuse de reception
    try {
        $corpsComplet = $MailItem.Body
        $premierMsg = $corpsComplet
        $posFrom = $corpsComplet.IndexOf("`nFrom:")
        if ($posFrom -lt 0) { $posFrom = $corpsComplet.IndexOf("`nDe :") }
        if ($posFrom -lt 0) { $posFrom = $corpsComplet.IndexOf("`nDe:") }
        if ($posFrom -gt 0) { $premierMsg = $corpsComplet.Substring(0, $posFrom) }
        $premierMsg = $premierMsg -replace '(?s)Avertissement\s*:.*?trouver\s*!\s*', ''
        $premierMsg = $premierMsg.Trim()
        $motsPremierMsg = ($premierMsg -split '\s+' | Where-Object { $_.Length -gt 0 }).Count
        $contientChiffres = $premierMsg -match '\d{2,}'
        $nomsPJcourt = ($MailItem.Attachments | ForEach-Object { $_.FileName }) -join " "
        $pjConfirmation = $nomsPJcourt -match '(?i)(order.?ack|confirmation|sales.?order|accus.+r.+ception)'
        if ($motsPremierMsg -le 30 -and -not $contientChiffres -and -not $pjConfirmation -and $MailItem.Attachments.Count -eq 0) {
            Write-Log "INFO  Filtre rapide : message court ($motsPremierMsg mots, pas de chiffres, pas de PJ) -- IGNORER : $($MailItem.Subject)"
            return @{ EstConfirmation = $false; Confiance = 0.95; VerifierCorps = $false; TexteBrut = "DECISION: IGNORER`nCONFIANCE: 0.95`nRAISON: Message court sans donnees chiffrees ni PJ"; Exclu = $false }
        }
    } catch {}

    # Filtre rapide -- confirmation d'expedition / shipping (pas de prix a verifier)
    try {
        $sujetLower = $MailItem.Subject.ToLower()
        $corpsLower = if ($corpsComplet) { $corpsComplet.ToLower() } else { $MailItem.Body.ToLower() }
        $nomsPJ = ($MailItem.Attachments | ForEach-Object { $_.FileName }) -join " "
        $nomsPJLower = $nomsPJ.ToLower()

        $sujetExpedition = $sujetLower -match '(confirmation\s+d.exp[ée]di|shipping\s+confirm|shipment\s+(confirm|notif)|dispatch\s+confirm|exp[ée]di[ée]|has\s+shipped|order\s+shipped)'
        $pjExpedition = $nomsPJLower -match '(s-shpt|ship|bol[^t]|packing|dispatch|waybill|tracking)'
        $corpsExpedition = $corpsLower -match '(a [ée]t[ée] exp[ée]di[ée]e?|has been shipped|has shipped|order shipped|commande exp[ée]di[ée]e|num[ée]ro de suivi|tracking number|shipped via|exp[ée]di[ée] par)'
        # Verifier qu'il n'y a PAS de tableau de prix dans le corps (signe de vraie confirmation)
        $contientPrix = $corpsLower -match '(unit\s*price|prix\s*unit|total\s*price|net\s*amount|montant|price\s*each|\$\s*\d+[.,]\d{2})'

        if (($sujetExpedition -or ($pjExpedition -and $corpsExpedition)) -and -not $contientPrix) {
            Write-Log "INFO  Filtre rapide : confirmation d'expedition (sujet=$sujetExpedition, PJ=$pjExpedition, corps=$corpsExpedition) -- IGNORER : $($MailItem.Subject)"
            return @{ EstConfirmation = $false; Confiance = 0.95; VerifierCorps = $false; TexteBrut = "DECISION: IGNORER`nCONFIANCE: 0.95`nRAISON: Confirmation d'expedition sans prix a verifier"; Exclu = $false }
        }
    } catch {}

    # Historique comme contexte seulement (pas comme filtre)
    $compteurs = Get-CompteursFournisseur $adresseExp
    $contexteHistorique = ""
    $totalConnu = $compteurs.Oui + $compteurs.Non
    if ($totalConnu -gt 0) {
        $contexteHistorique = "HISTORIQUE $adresseExp : $($compteurs.Oui) confirmation(s) passees, $($compteurs.Non) non-confirmation(s)."
    }

    $sysPrompt = @"
Tu es un detecteur de confirmations de commandes pour Gromec Inc. (distributeur industriel, Quebec).
Ta tache est SIMPLE : determiner si un courriel de fournisseur doit etre TRAITE (compare avec la commande SAP) ou IGNORE.

TRAITER UNIQUEMENT si le courriel est une VRAIE confirmation de commande contenant des PRIX ou QUANTITES a verifier :
- Un PDF "Order Acknowledgement", "Sales Order", "Accuse de reception", "Confirmation" avec des prix/quantites
- Le fournisseur confirme avoir recu/traite une commande Gromec (numero 9XXXXXX) ET fournit un tableau de prix ou quantites
- Un tableau de lignes de commande (items, prix, quantites) dans le corps OU une piece jointe PDF
ACTION_REQUISE : le fournisseur demande une action/decision a Gromec AVANT de traiter la commande :
- Ecart de quantite ("qty discrepancy", "quantity differs")
- Prix a confirmer ("please confirm pricing", "price difference")
- PO revise requis ("revised PO required", "order on hold")
- Probleme bloquant ("await your confirmation to proceed", "need your approval")
=> DECISION=TRAITER + QTYPE=ACTION_REQUISE (pas CONFIRMATION)
ATTENTION : ACTION_REQUISE exige AUSSI des donnees chiffrees (prix, quantites, tableau). Un message vague qui MENTIONNE un ecart ou un credit futur sans fournir de chiffres precis n'est PAS ACTION_REQUISE, c'est IGNORER. Exemples a IGNORER :
- "partial shipped, will process credit for price difference" (aucun chiffre)
- "we will send revised pricing shortly" (pas encore de prix)
- "noted, will advise on qty" (aucun detail)

IMPORTANT : la presence d'un numero de commande, d'un nom de fournisseur ou du mot "commande"/"order" ne suffit PAS. Il faut des DONNEES CHIFFREES (prix, quantites, montants) pour classifier TRAITER ou ACTION_REQUISE.

IGNORER si le courriel correspond a une de ces categories :
- Newsletter, publicite, promotion sans lien avec une commande specifique
- Auto-reply generique sans contenu ("out of office", "message received")
- Avis d'expedition/tracking SANS prix ni quantites a verifier (juste "your order shipped", tracking number)
- Facturation pure (facture, credit, paiement) sans reference a des prix/quantites de commande
- Communication a un TIERS (transporteur, autre entreprise) ou Gromec est seulement en CC
- Courriel interne Gromec
- Certificats (MTR), documents qualite, bons de livraison sans prix
- Bons d'emballage (packing slips), bordereaux d'expedition, documents de transport
- Notes d'expedition courtes listant des codes articles avec poids/boites SANS prix (ex: "10723778-9009742-1boite 5lbs") -- ce sont des avis de livraison, pas des confirmations
- Transfert (FW/TR) ou reponse simple (Re:) a un PO Gromec SANS contenu de confirmation (pas de prix, pas de tableau, juste le PO original transfere ou un "bien recu" / "noted" / "we will review")
- Simple accuse de reception ou reponse courte du fournisseur : "merci", "merci bien recu", "thank you", "noted", "ok", "we acknowledge receipt", "we got your PO", "bon de commande revise", "will do" -- meme si la CHAINE de courriels en-dessous contient le PO original avec des prix. SEUL le message le plus recent (en haut) compte : s'il ne contient PAS de nouveaux prix/quantites/tableau du fournisseur, c'est IGNORER avec CONFIANCE >= 0.90. Un message de moins de 30 mots sans chiffres est presque toujours un accuse de reception
- Le courriel mentionne un numero de commande 9XXXXXX mais ne contient AUCUN prix, quantite ou tableau -- la simple presence d'un numero de commande ne suffit PAS a classifier comme confirmation

CHAINE DE COURRIELS : le corps peut contenir des reponses empilees. Analyse le message le
plus recent (en haut). Le reste sert de contexte pour identifier le numero de commande.
$(if ($correctionsClassif -ne "") { "`nCORRECTIONS DE L'UTILISATEUR (erreurs passees a eviter) :`n$correctionsClassif`n" })
Reponds EXACTEMENT en ce format (rien d'autre) :
DECISION: TRAITER/IGNORER
QTYPE: CONFIRMATION/ACTION_REQUISE
CONFIANCE: 0.00 a 1.00
SOURCE: PDF/CORPS
RAISON: une phrase courte expliquant ta decision
"@

    $corps = $MailItem.Body
    if ($corps.Length -gt 5000) { $corps = $corps.Substring(0, 5000) }
    $nomsPJ = ($MailItem.Attachments | ForEach-Object { $_.FileName }) -join ", "

    # Extraire les destinataires TO et CC pour aider la classification
    $destTO = ""
    $destCC = ""
    try {
        $recips = $MailItem.Recipients
        $toList = @()
        $ccList = @()
        foreach ($r in $recips) {
            $addr = $r.Address
            if ($r.Type -eq 1) { $toList += "$($r.Name) <$addr>" }    # olTo
            elseif ($r.Type -eq 2) { $ccList += "$($r.Name) <$addr>" } # olCC
        }
        $destTO = if ($toList.Count -gt 0) { $toList -join "; " } else { "(inconnu)" }
        $destCC = if ($ccList.Count -gt 0) { $ccList -join "; " } else { "(aucun)" }
    } catch {
        $destTO = "(impossible a extraire)"
        $destCC = "(impossible a extraire)"
    }

    $sujetPropre = $MailItem.Subject -replace '^\[(X|OK[!?]?|Reclass\.)\s*\d*%?\]\s*', ''
    $usrPrompt = "$contexteHistorique`n`nExpediteur: $($MailItem.SenderName) <$adresseExp>`nDestinataire (TO): $destTO`nCC: $destCC`nSujet: $sujetPropre`nPieces jointes: $nomsPJ`n`nCorps du courriel:`n$corps"

    # Construire les messages avec PJ PDF incluses
    $contenuMessages = @(@{ type = "text"; text = $usrPrompt })

    foreach ($pj in $MailItem.Attachments) {
        if ($pj.FileName -like "*.pdf") {
            try {
                $cheminTemp = Join-Path $env:TEMP "classif_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($pj.FileName)"
                $pj.SaveAsFile($cheminTemp)
                $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($cheminTemp))
                Remove-Item $cheminTemp -Force -ErrorAction SilentlyContinue
                $contenuMessages += @{
                    type   = "document"
                    source = @{ type = "base64"; media_type = "application/pdf"; data = $b64 }
                }
            } catch {}
        }
    }

    $body = @{
        model      = "claude-sonnet-5"
        max_tokens = 200
        system     = $sysPrompt
        messages   = @(@{ role = "user"; content = $contenuMessages })
    } | ConvertTo-Json -Depth 15

    $headers = @{ "x-api-key" = $ClaudeApiKey; "anthropic-version" = "2023-06-01"; "anthropic-beta" = "pdfs-2024-09-25" }
    $delai = 2
    for ($tentative = 1; $tentative -le 3; $tentative++) {
        try {
            $rep = Invoke-RestMethod -Uri $ClaudeApiUrl -Method Post -Headers $headers -Body $body -ContentType "application/json; charset=utf-8" -TimeoutSec 60
            $texte = ($rep.content | Where-Object { $_.type -eq "text" } | Select-Object -First 1).text

            $decision  = if ($texte -match "DECISION:\s*(TRAITER|IGNORER)") { $Matches[1] } else { "TRAITER" }
            $qtype     = if ($texte -match "QTYPE:\s*(CONFIRMATION|ACTION_REQUISE)") { $Matches[1] } else { "CONFIRMATION" }
            $confiance = if ($texte -match "CONFIANCE:\s*([\d.]+)")         { [double]$Matches[1] } else { 0.5 }
            $source    = if ($texte -match "SOURCE:\s*(PDF|CORPS)")         { $Matches[1] } else { "PDF" }
            $raison    = if ($texte -match "RAISON:\s*(.+)")               { $Matches[1].Trim() } else { "" }
            $estConf   = ($decision -eq "TRAITER")
            $poRevise  = ($qtype -eq "ACTION_REQUISE")

            Write-Audit "Classification (Claude Sonnet)" "--- PROMPT UTILISATEUR ---`n$usrPrompt`n`n--- REPONSE BRUTE ---`n$texte`n`n--- INTERPRETATION ---`nDECISION=$decision  QTYPE=$qtype  CONFIANCE=$confiance  SOURCE=$source`nRAISON=$raison`n=> EstConfirmation=$estConf  PoReviseRequis=$poRevise"

            if ($poRevise) { Write-Log "INFO  Classificateur : ACTION_REQUISE detecte -- le fournisseur demande une action a Gromec" }

            return @{ EstConfirmation = $estConf; Confiance = $confiance; VerifierCorps = ($source -eq "CORPS"); TexteBrut = $texte; Exclu = $false; PoReviseRequis = $poRevise }
        } catch {
            if ($tentative -eq 3) {
                return @{ EstConfirmation = $false; Confiance = 0.0; VerifierCorps = $false; TexteBrut = "ERREUR: $($_.Exception.Message)"; Exclu = $false }
            }
            Start-Sleep -Seconds $delai
            $delai *= 2
        }
    }
}

function Invoke-ValidationSonnet {
    param($MailItem, $analyseHaiku)

    $adresseExp = (Get-AdresseSMTP $MailItem)
    $corps = $MailItem.Body
    if ($corps.Length -gt 5000) { $corps = $corps.Substring(0, 5000) }
    $nomsPJ = ($MailItem.Attachments | ForEach-Object { $_.FileName }) -join ", "

    $destTO = ""
    $destCC = ""
    try {
        $recips = $MailItem.Recipients
        $toList = @()
        $ccList = @()
        foreach ($r in $recips) {
            $addr = $r.Address
            if ($r.Type -eq 1) { $toList += "$($r.Name) <$addr>" }
            elseif ($r.Type -eq 2) { $ccList += "$($r.Name) <$addr>" }
        }
        $destTO = if ($toList.Count -gt 0) { $toList -join "; " } else { "(inconnu)" }
        $destCC = if ($ccList.Count -gt 0) { $ccList -join "; " } else { "(aucun)" }
    } catch {
        $destTO = "(impossible a extraire)"
        $destCC = "(impossible a extraire)"
    }

    $haikuQtype = if ($analyseHaiku.TexteBrut -match "QTYPE:\s*(\S+)") { $Matches[1] } else { "?" }
    $haikuConf = [math]::Round($analyseHaiku.Confiance * 100)

    $sysPrompt = @"
Tu es un validateur expert pour Gromec Inc. (distributeur industriel, Quebec).
Un premier classificateur (Haiku) a analyse ce courriel et a donne son verdict.
Tu dois le VALIDER ou le CORRIGER avec ton analyse independante.

Le premier classificateur a dit:
- Type: $haikuQtype
- Est une confirmation: $(if($analyseHaiku.EstConfirmation){'OUI'}else{'NON'})
- Confiance: $haikuConf%
- Source (PDF ou corps): $(if($analyseHaiku.VerifierCorps){'CORPS'}else{'PDF'})

DEFINITION D'UNE CONFIRMATION DE COMMANDE:
Le fournisseur CONFIRME avoir recu et accepte la commande de Gromec, avec des
donnees concretes (prix, quantites, delai, numero de commande du fournisseur).
Le document-cle est souvent un PDF "Order Acknowledgement" / "Accuse de reception".

CE QUI N'EST PAS UNE CONFIRMATION:
- Avis d'expedition (tracking, BOL, "ships today")
- Suivi de statut ("on surveille", "c'est en backorder")
- Facturation (credit, facture, litige)
- Transport/logistique (pickup, ramassage, connaissement)
- Communication a un tiers ou Gromec est en CC seulement
- Devis, propositions, newsletters
- Action requise par le client (PO revise, confirmation de prix)

REGLES:
- Analyse le courriel de facon INDEPENDANTE, ne te fie pas au verdict de Haiku
- Si Gromec est en CC seulement et le TO est un tiers -> PAS une confirmation
- Evalue UNIQUEMENT le dernier message de la chaine (le plus recent, en haut)
- En cas de doute, prefere NON (moins grave de manquer une confirmation que de
  traiter un email non pertinent comme confirmation)

Reponds EXACTEMENT en ce format:
RAISONNEMENT: (1-2 phrases expliquant ta decision)
CONFIRMATION: OUI/NON
CONFIANCE: 0.00
SOURCE: PDF/CORPS
"@

    $usrPrompt = "Expediteur: $($MailItem.SenderName) <$adresseExp>`nDestinataire (TO): $destTO`nCC: $destCC`nSujet: $($MailItem.Subject)`nPieces jointes: $nomsPJ`n`nCorps du courriel:`n$corps"

    $contenuMessages = @(@{ type = "text"; text = $usrPrompt })
    foreach ($pj in $MailItem.Attachments) {
        if ($pj.FileName -like "*.pdf") {
            try {
                $cheminTemp = Join-Path $env:TEMP "sonnet_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($pj.FileName)"
                $pj.SaveAsFile($cheminTemp)
                $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($cheminTemp))
                Remove-Item $cheminTemp -Force -ErrorAction SilentlyContinue
                $contenuMessages += @{
                    type   = "document"
                    source = @{ type = "base64"; media_type = "application/pdf"; data = $b64 }
                }
            } catch {}
        }
    }

    $body = @{
        model      = "claude-sonnet-5"
        max_tokens = 200
        system     = $sysPrompt
        messages   = @(@{ role = "user"; content = $contenuMessages })
    } | ConvertTo-Json -Depth 15

    $headers = @{ "x-api-key" = $ClaudeApiKey; "anthropic-version" = "2023-06-01"; "anthropic-beta" = "pdfs-2024-09-25" }
    $delai = 2
    for ($tentative = 1; $tentative -le 3; $tentative++) {
        try {
            $rep = Invoke-RestMethod -Uri $ClaudeApiUrl -Method Post -Headers $headers -Body $body -ContentType "application/json; charset=utf-8" -TimeoutSec 60
            $texte = ($rep.content | Where-Object { $_.type -eq "text" } | Select-Object -First 1).text

            $confirmation = if ($texte -match "CONFIRMATION:\s*(OUI|NON)") { $Matches[1] } else { "NON" }
            $confiance    = if ($texte -match "CONFIANCE:\s*([\d.]+)")     { [double]$Matches[1] } else { 0.5 }
            $source       = if ($texte -match "SOURCE:\s*(PDF|CORPS)")     { $Matches[1] } else { "PDF" }
            $raisonnement = if ($texte -match "RAISONNEMENT:\s*(.+?)(?=\n|$)") { $Matches[1] } else { "" }
            $estConf      = ($confirmation -eq "OUI")

            Write-Audit "Validation (Claude Sonnet)" "--- PROMPT UTILISATEUR ---`n$usrPrompt`n`n--- REPONSE BRUTE ---`n$texte`n`n--- INTERPRETATION ---`nCONFIRMATION=$confirmation  CONFIANCE=$confiance  SOURCE=$source`nRAISONNEMENT=$raisonnement"

            return @{ EstConfirmation = $estConf; Confiance = $confiance; VerifierCorps = ($source -eq "CORPS"); Raisonnement = $raisonnement }
        } catch {
            if ($tentative -eq 3) {
                Write-Log "ERREUR Sonnet a echoue apres 3 tentatives: $($_.Exception.Message)"
                return @{ EstConfirmation = $analyseHaiku.EstConfirmation; Confiance = 0.0; VerifierCorps = $analyseHaiku.VerifierCorps; Raisonnement = "ERREUR SONNET - fallback Haiku" }
            }
            Start-Sleep -Seconds $delai
            $delai *= 2
        }
    }
}

# =====================================================================
# FONCTIONS - Reponses aux relances de date de livraison
# (onglet outils/relance-fournisseur.html -> file gromec_vba/relance_auto)
# =====================================================================

function Test-EstReponseRelance {
    <#
    Detecte si un courriel entrant est une reponse a une relance de date de
    livraison (sujet "Relance - Commande ..." ou reponse Outlook
    "RE: Relance - Commande ..."). Independant du classifieur Claude
    (Invoke-ClassifierCourriel) : ce n'est pas une confirmation de commande,
    pas la peine d'y depenser un appel API ni de risquer une mauvaise
    classification.
    #>
    param($MailItem)
    return [bool]($MailItem.Subject -match "(?i)relance")
}

function Invoke-TraiterReponseRelance {
    <#
    Extrait, via Claude, la date de livraison confirmee par le fournisseur
    pour chaque commande mentionnee dans le sujet/corps, puis :
      - ecrit gromec_vba/relance_dates_confirmees/{BC} pour que l'onglet web
        marque automatiquement la commande "date obtenue" (etatRelance) ;
      - met en file gromec_vba/sap_shipdate_a_synchroniser/{BC} pour que
        SyncDTW.ps1 pousse la date dans SAP (ShipDate) via DTW.
    Ne modifie jamais SAP directement -- se contente d'ecrire dans Firebase,
    exactement comme le reste du pipeline (SyncDTW.ps1 fait l'ecriture SAP).
    #>
    param($Namespace, $MailItem)

    $adresseExp = Get-AdresseSMTP $MailItem
    $sujet = $MailItem.Subject
    $corps = $MailItem.Body

    $commandes = @(([regex]::Matches("$sujet `n $corps", '\b9\d{6}\b') | ForEach-Object { $_.Value }) | Select-Object -Unique)

    if ($commandes.Count -eq 0) {
        Write-Log "INFO  Reponse de relance sans no de commande detecte dans le sujet/corps ($adresseExp) -- ignoree."
        return
    }

    Write-Log "INFO  Reponse de relance detectee de $adresseExp pour commande(s) $($commandes -join ', ')."

    $prompt = @"
Voici un courriel recu d'un fournisseur, en reponse a une demande de date de
livraison envoyee par Gromec pour la ou les commandes suivantes : $($commandes -join ', ').

Corps du courriel :
---
$corps
---

Pour CHAQUE commande listee ci-dessus, indique la date de livraison que le
fournisseur confirme dans ce courriel, si elle est mentionnee explicitement
avec une date calendaire precise (une formulation vague comme "la semaine
prochaine" ou "bientot" NE COMPTE PAS). Si le fournisseur ne donne pas de
date precise pour une commande, ecris AUCUNE.

Format de reponse STRICT, une ligne par commande, rien d'autre :
NUMERO_COMMANDE|AAAA-MM-JJ
ou
NUMERO_COMMANDE|AUCUNE
"@

    $reponse = Invoke-ClaudeMessage "" $prompt
    if ($reponse -like "ERREUR:*") {
        Write-Log "ERREUR  Extraction de date de relance (Claude) : $reponse"
        return
    }

    $dateRe = '^\d{4}-\d{2}-\d{2}$'
    foreach ($ligne in ($reponse -split "`r?`n")) {
        $ligne = $ligne.Trim()
        if ($ligne -notmatch '^\d{7}\|') { continue }
        $parts = $ligne -split '\|', 2
        $bc = $parts[0].Trim()
        $dateTxt = $parts[1].Trim()
        if ($dateTxt -eq "AUCUNE" -or $dateTxt -notmatch $dateRe) { continue }
        if ($commandes -notcontains $bc) { continue }

        Write-Log "INFO  Date de livraison confirmee pour BC $bc : $dateTxt (source: $adresseExp)"

        # Amorce le cache local des lignes du PO (necessaire a SyncDTW.ps1 pour
        # savoir sur quelles lignes SAP appliquer la date) s'il n'existe pas
        # deja -- retrouve le BC envoye a l'origine dans les Elements envoyes
        # et l'extrait via Claude, exactement comme le fait deja le flux de
        # confirmation normal (Get-ItemsCommandeGromec).
        $fichierCachePO = Join-Path $DossierCachePO "$bc.json"
        if (-not (Test-Path $fichierCachePO)) {
            try {
                $mailEnvoye = Find-CourrielEnvoyeCorrespondant $Namespace $MailItem $bc
                if ($mailEnvoye) {
                    $cheminPOTemp = $null
                    foreach ($piece in $mailEnvoye.Attachments) {
                        if ($piece.FileName -like "*.pdf") {
                            $cheminPOTemp = Join-Path $env:TEMP "po_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($piece.FileName)"
                            $piece.SaveAsFile($cheminPOTemp)
                            break
                        }
                    }
                    if ($cheminPOTemp) {
                        Get-ItemsCommandeGromec $cheminPOTemp $bc | Out-Null
                        Remove-Item $cheminPOTemp -Force -ErrorAction SilentlyContinue
                        Write-Log "INFO  Cache PO amorce pour BC $bc a partir du courriel envoye retrouve."
                    } else {
                        Write-Log "WARN  BC $bc : courriel envoye retrouve mais sans PJ PDF -- cache PO non amorce."
                    }
                } else {
                    Write-Log "WARN  BC $bc : courriel envoye introuvable -- cache PO non amorce, SyncDTW.ps1 ne pourra pas appliquer la date."
                }
            } catch {
                Write-Log "WARN  Amorce du cache PO pour BC $bc a echoue : $($_.Exception.Message)"
            }
        }

        Set-DateLivraisonConfirmee -NumeroBC $bc -Date $dateTxt -Source "relance" -Expediteur $adresseExp -Sujet $sujet
    }
}

function Set-DateLivraisonConfirmee {
    <#
    Point d'ecriture UNIQUE pour une date de livraison confirmee par un
    fournisseur, peu importe d'ou elle vient (reponse a une relance, ou
    confirmation de commande normale). Ecrit dans gromec_vba/relance_dates_confirmees
    (pour l'onglet web) et met en file gromec_vba/sap_shipdate_a_synchroniser
    (pour SyncDTW.ps1) -- jamais d'ecriture SAP directe ici.
    #>
    param([string]$NumeroBC, [string]$Date, [string]$Source, [string]$Expediteur, [string]$Sujet)
    try {
        $bodyConfirm = @{
            docNum = $NumeroBC; date = $Date; source = $Source; expediteur = $Expediteur
            sujet = $Sujet; recuLe = (Get-Date).ToString("o")
        } | ConvertTo-Json -Compress
        Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/relance_dates_confirmees/$NumeroBC.json" -Method Put -Body $bodyConfirm -ContentType "application/json" -TimeoutSec 15 | Out-Null

        $bodyDtw = @{
            docNum = $NumeroBC; date = $Date; statut = "attente"; dateAjout = (Get-Date).ToString("o")
        } | ConvertTo-Json -Compress
        Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/sap_shipdate_a_synchroniser/$NumeroBC.json" -Method Put -Body $bodyDtw -ContentType "application/json" -TimeoutSec 15 | Out-Null

        Write-Log "INFO  Date de livraison confirmee pour BC $NumeroBC : $Date (source: $Source / $Expediteur)"
    } catch {
        Write-Log "ERREUR  Ecriture Firebase pour date de livraison BC ${NumeroBC} : $($_.Exception.Message)"
    }
}

function Get-DateLivraisonConfirmeeParFournisseur {
    <#
    Question CIBLEE et INDEPENDANTE de l'extraction principale (Get-ItemsFournisseur /
    Get-ItemsFournisseurDepuisCorps) -- n'a aucun impact sur elles, ne modifie pas
    leur prompt deja tres travaille. Volontairement tres conservatrice : en cas
    du moindre doute (dates differentes selon les lignes, estimation vague,
    plage de dates), retourne AUCUNE plutot que de risquer une mauvaise date
    dans SAP.
    #>
    param($MailItem)

    $corps = $MailItem.Body
    if ($corps.Length -gt 4000) { $corps = $corps.Substring(0, 4000) }

    $contenuMessages = @(@{ type = "text"; text = "Sujet: $($MailItem.Subject)`n`nCorps du courriel:`n$corps" })
    foreach ($pj in $MailItem.Attachments) {
        if ($pj.FileName -like "*.pdf") {
            try {
                $cheminTemp = Join-Path $env:TEMP "datepdf_$([guid]::NewGuid().ToString('N').Substring(0,8))_$($pj.FileName)"
                $pj.SaveAsFile($cheminTemp)
                $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($cheminTemp))
                Remove-Item $cheminTemp -Force -ErrorAction SilentlyContinue
                $contenuMessages += @{ type = "document"; source = @{ type = "base64"; media_type = "application/pdf"; data = $b64 } }
            } catch {}
        }
    }

    $sysPrompt = @"
Tu lis un courriel de confirmation de commande envoye par un fournisseur a
Gromec Inc. (texte du courriel et pieces jointes PDF s'il y en a). Determine
UNIQUEMENT si ce fournisseur confirme, de facon claire et non ambigue, UNE
SEULE date de livraison precise pour L'ENSEMBLE de la commande.

Reponds AUCUNE (sans hesiter) si :
- differents articles de la commande ont des dates de livraison differentes
- la date est une estimation vague ("2-3 semaines", "fin du mois", "bientot")
- c'est une plage de dates plutot qu'une date precise
- tu as le moindre doute

Reponds STRICTEMENT sur une seule ligne :
DATE|AAAA-MM-JJ
ou
DATE|AUCUNE
"@

    $body = @{
        model      = $ClaudeModel
        max_tokens = 60
        system     = $sysPrompt
        messages   = @(@{ role = "user"; content = $contenuMessages })
    } | ConvertTo-Json -Depth 15

    $headers = @{ "x-api-key" = $ClaudeApiKey; "anthropic-version" = "2023-06-01"; "anthropic-beta" = "pdfs-2024-09-25" }
    try {
        $rep = Invoke-RestMethod -Uri $ClaudeApiUrl -Method Post -Headers $headers -Body $body -ContentType "application/json; charset=utf-8" -TimeoutSec 45
        $texte = ($rep.content | Where-Object { $_.type -eq "text" } | Select-Object -First 1).text
        if ($texte -match "DATE\|(\d{4}-\d{2}-\d{2})") { return $Matches[1] }
    } catch {
        Write-Log "WARN  Get-DateLivraisonConfirmeeParFournisseur : $($_.Exception.Message)"
    }
    return $null
}

function Invoke-TraiterNouveauCourriel {
    param($Namespace, $MailItem, [bool]$ForcerTraitement = $false)

    $convID = $MailItem.ConversationID
    if (-not $ForcerTraitement) {
        if (Test-ConversationTraitee $convID) { return }
        Set-ConversationTraitee $convID
    }

    # Point 3 : skip si deja classifie (categorie verte ou rouge)
    if (-not $ForcerTraitement) {
        $cats = $MailItem.Categories
        if ($cats -like "*Confirmation OK*" -or $cats -like "*Confirmation - Ecart*") {
            return
        }
    }

    $adresseExp = (Get-AdresseSMTP $MailItem)
    $seuilAuto  = $Script:ParamSeuilConfiance

    # Filtre domaine exclu avant d'appeler Haiku
    if (Test-DomaineExclu $adresseExp) {
        Write-Log "INFO  Domaine exclu -- courriel ignore : $adresseExp"
        Save-SiContientBC $MailItem
        return
    }

    # Filtre par sujet -- courriels non pertinents (liste configurable via le dashboard)
    foreach ($motif in $Script:SujetsExclus) {
        if ($motif -and $MailItem.Subject -like "*$motif*") {
            Write-Log "INFO  Sujet exclu ($motif) -- courriel ignore : $($MailItem.Subject)"
            Save-SiContientBC $MailItem
            return
        }
    }

    # Filtre rapide : si Gromec est en CC seulement (pas en TO) et le destinataire
    # principal est un tiers non-Gromec, c'est probablement un courriel de transport
    # ou coordination ou Gromec est en copie par courtoisie -- skip sans appeler Haiku
    if (-not $ForcerTraitement) {
        try {
            $gromecEnTO = $false
            $gromecEnCC = $false
            $autreTiersEnTO = $false
            foreach ($r in $MailItem.Recipients) {
                $rAddr = ""
                try { $rAddr = $r.Address.ToLower() } catch { try { $rAddr = $r.AddressEntry.GetExchangeUser().PrimarySmtpAddress.ToLower() } catch {} }
                if ($rAddr -like "*@gromec.com") {
                    if ($r.Type -eq 1) { $gromecEnTO = $true } else { $gromecEnCC = $true }
                } elseif ($r.Type -eq 1 -and $rAddr -ne "") {
                    $autreTiersEnTO = $true
                }
            }
            if ($gromecEnCC -and -not $gromecEnTO -and $autreTiersEnTO) {
                Write-Log "INFO  Gromec en CC seulement (TO = tiers) -- courriel ignore : $($MailItem.Subject)"
                Save-SiContientBC $MailItem
                return
            }
        } catch {}
    }

    # Reponse a une relance de date de livraison (onglet relance-fournisseur) :
    # traitement dedie, avant le classifieur de confirmation -- ce n'est pas
    # une confirmation de commande, inutile d'y depenser un appel Claude Haiku
    # ni de risquer une mauvaise classification.
    if (Test-EstReponseRelance $MailItem) {
        Invoke-TraiterReponseRelance $Namespace $MailItem
        if (-not $ForcerTraitement) { Set-ConversationTraitee $convID }
        return
    }

    # Claude Sonnet analyse le courriel avec PJ incluses
    $analyse = Invoke-ClassifierCourriel $MailItem
    $Script:PoReviseRequis = $analyse.PoReviseRequis
    $Script:EstActionRequise = $false

    $pctAffiche = [math]::Round($analyse.Confiance * 100)

    $estConfirmation = $false
    $verifierCorps   = $false

    if ($ForcerTraitement) {
        Write-Log "INFO  Mode -Force : traitement force comme confirmation (Sonnet: $(if($analyse.EstConfirmation){'TRAITER'}else{'IGNORER'}) $([math]::Round($analyse.Confiance*100))%)"
        $estConfirmation = $true
        $verifierCorps   = $analyse.VerifierCorps
        $statutCorpsConnu = Get-StatutCorpsConnu $adresseExp
        if ($statutCorpsConnu -eq "CORPS") { $verifierCorps = $true }
        if ($statutCorpsConnu -eq "PDF")   { $verifierCorps = $false }
        Write-Audit "Choix du mode CORPS vs PDF (Force)" "Jugement de Sonnet (SOURCE): $(if($analyse.VerifierCorps){'CORPS'}else{'PDF'})`nApprentissage connu pour $adresseExp : $statutCorpsConnu`n=> Mode final retenu: $(if($verifierCorps){'CORPS'}else{'PDF'})"

    } else {
        # Logique autonome -- Sonnet decide, filets de securite en renfort
        $compteurs = Get-CompteursFournisseur $adresseExp
        $fournisseurConnu = ($compteurs.Oui -ge 3 -and $compteurs.Oui -gt $compteurs.Non)

        # Filet de securite : mots-cles forts dans les PJ
        $motsClesPJ = $false
        try {
            foreach ($pj in $MailItem.Attachments) {
                if ($pj.FileName -match '(?i)(order.?ack|confirmation|sales.?order|accus.+r.+ception)' -and
                    $pj.FileName -notmatch '(?i)(packing.?slip|bon.?d.?emballage|shipping|bordereau|MTR|mill.?test)') {
                    $motsClesPJ = $true; break
                }
            }
        } catch {}

        # Filet de securite : mots-cles forts dans le sujet
        $motsClesSujet = $false
        if ($MailItem.Subject -match '(?i)(order.?ack|confirmation|accus.+r.+ception|sales.?order)') {
            $motsClesSujet = $true
        }

        if ($analyse.EstConfirmation -and $Script:PoReviseRequis) {
            # Sonnet dit TRAITER + ACTION_REQUISE : le fournisseur demande une action
            # On traite quand meme mais avec marqueur orange
            $estConfirmation = $true
            $Script:EstActionRequise = $true
            $verifierCorps   = $analyse.VerifierCorps
            Set-ReponseFournisseur $adresseExp $true
            if ($analyse.VerifierCorps) { Set-ReponseCorps $adresseExp $true } else { Set-ReponseCorps $adresseExp $false }
            Set-PrefixeSujet $MailItem "[ACT $pctAffiche%]"
            try {
                $catACT = "Action requise"
                $ns = $MailItem.Application.GetNamespace("MAPI")
                $existe = $false
                foreach ($cat in $ns.Categories) { if ($cat.Name -eq $catACT) { $existe = $true; break } }
                if (-not $existe) { $ns.Categories.Add($catACT, 3) }  # 3 = olCategoryColorOrange
            } catch {}
            Write-Log "INFO  ACTION_REQUISE ($pctAffiche%) : traitement comme confirmation avec marqueur orange"

        } elseif ($analyse.EstConfirmation) {
            # Sonnet dit TRAITER
            $estConfirmation = $true
            $verifierCorps   = $analyse.VerifierCorps
            Set-ReponseFournisseur $adresseExp $true
            if ($analyse.VerifierCorps) { Set-ReponseCorps $adresseExp $true } else { Set-ReponseCorps $adresseExp $false }
            Set-PrefixeSujet $MailItem "[OK $pctAffiche%]"
            Write-Log "INFO  Auto TRAITER ($pctAffiche%) : $($MailItem.Subject)"

        } elseif ($motsClesPJ -or $motsClesSujet) {
            # Sonnet dit IGNORER mais un signal fort contredit -- traiter quand meme
            $estConfirmation = $true
            $verifierCorps   = $analyse.VerifierCorps
            Set-ReponseFournisseur $adresseExp $true
            if ($analyse.VerifierCorps) { Set-ReponseCorps $adresseExp $true } else { Set-ReponseCorps $adresseExp $false }
            $raisons = @()
            if ($motsClesPJ)      { $raisons += "PJ suspecte" }
            if ($motsClesSujet)   { $raisons += "sujet suspect" }
            Set-PrefixeSujet $MailItem "[OK! $pctAffiche%]"
            Write-Log "INFO  Auto TRAITER (filet: $($raisons -join ', ')) : $($MailItem.Subject)"

        } elseif (-not $analyse.EstConfirmation -and $analyse.Confiance -ge 0.75) {
            # Sonnet dit IGNORER avec 75%+ de confiance et aucun signal fort
            Set-ReponseFournisseur $adresseExp $false
            Set-PrefixeSujet $MailItem "[X $pctAffiche%]"
            Write-Log "INFO  Skip auto (IGNORER a ${pctAffiche}%) : $($MailItem.Subject)"
            Save-SiContientBC $MailItem
            return

        } elseif ($analyse.TexteBrut -like "ERREUR:*") {
            # Erreur API Sonnet -- ne pas traiter comme confirmation, ignorer
            Set-PrefixeSujet $MailItem "[ERR]"
            Write-Log "WARN  Erreur API Sonnet, courriel ignore : $($analyse.TexteBrut) -- $($MailItem.Subject)"
            Save-SiContientBC $MailItem
            return

        } else {
            # Sonnet dit IGNORER mais pas assez confiant -- traiter par precaution
            $estConfirmation = $true
            $verifierCorps   = $analyse.VerifierCorps
            Set-ReponseFournisseur $adresseExp $true
            if ($analyse.VerifierCorps) { Set-ReponseCorps $adresseExp $true } else { Set-ReponseCorps $adresseExp $false }
            Set-PrefixeSujet $MailItem "[OK? $pctAffiche%]"
            Write-Log "INFO  Auto TRAITER (doute, ${pctAffiche}%) : $($MailItem.Subject)"
        }

        # Mode corps/PDF : privilegier l'apprentissage existant
        $statutCorpsConnu = Get-StatutCorpsConnu $adresseExp
        if ($statutCorpsConnu -eq "CORPS") { $verifierCorps = $true }
        if ($statutCorpsConnu -eq "PDF")   { $verifierCorps = $false }
        Write-Audit "Choix du mode CORPS vs PDF" "Jugement de Claude (SOURCE): $(if($analyse.VerifierCorps){'CORPS'}else{'PDF'})`nApprentissage connu pour $adresseExp : $statutCorpsConnu`n=> Mode final retenu: $(if($verifierCorps){'CORPS'}else{'PDF'})"
    }

    if (-not $estConfirmation) { return }
    if (-not $ForcerTraitement) { Set-ConversationTraitee $convID }

    Invoke-TraiterComparaison $Namespace $MailItem -VerifierCorps $verifierCorps -ForcerTraitement $ForcerTraitement
}

# =====================================================================
# SYNCHRONISATION SAP (DTW)
# =====================================================================
# Synchronise les commandes "conformes" (statut=OK) vers SAP B1 en ecrivant
# U_NWR_ConfirmPO = "Y" sur le PO via DTW (Data Transfer Workbench), en
# ligne de commande. Appelee a la toute fin du programme principal.
#
# Traitement un PO a la fois (securitaire, facile a deboguer). Le fichier
# source DOIT etre en UTF-16 (Unicode) avec tabulation comme separateur,
# format attendu par le scenario ConfirmPO_PROD.xml.

$Script:DTW_Exe           = "C:\Program Files\sap\Data Transfer Workbench\DTW.exe"
$Script:DTW_TimeoutSecondes = 600  # tue si bloque plus de 10 min (ex: dialogue SAP cache)
$Script:DTW_ScenarioXml   = "U:\GromecOutlook\DTW\ConfirmPO_PROD.xml"
$Script:DTW_FichierSource = "U:\GromecOutlook\DTW\template.txt"
$Script:DTW_FirebaseUrl   = "https://gromec-outlook-vba-default-rtdb.firebaseio.com"

function Write-FichierSourceDTW {
    <#
    Ecrit le fichier source attendu par DTW pour UN SEUL PO.
    Format : 2 lignes d'en-tete identiques (DocNum / DocEntry / U_NWR_ConfirmPO),
    puis 1 ligne de donnees. Tabulation comme separateur, encodage Unicode (UTF-16 LE).

    Inclut des tentatives repetees en cas de verrou de fichier temporaire (DTW peut
    garder le fichier source "ouvert" brievement apres sa fermeture apparente).
    #>
    param(
        [Parameter(Mandatory)]
        [string]$DocNum,
        [int]$NombreTentatives = 8,
        [int]$DelaiSecondes = 3
    )

    $Tab = "`t"
    $Lignes = @(
        "DocNum${Tab}DocEntry${Tab}U_NWR_ConfirmPO",
        "DocNum${Tab}DocEntry${Tab}U_NWR_ConfirmPO",
        "${DocNum}${Tab}${Tab}Y"
    )
    $Contenu = ($Lignes -join "`r`n") + "`r`n"

    $DerniereErreur = $null
    for ($i = 1; $i -le $NombreTentatives; $i++) {
        try {
            [System.IO.File]::WriteAllText($Script:DTW_FichierSource, $Contenu, [System.Text.Encoding]::Unicode)
            return
        } catch {
            $DerniereErreur = $_
            Start-Sleep -Seconds $DelaiSecondes
        }
    }

    throw "Impossible d'ecrire le fichier source apres $NombreTentatives tentatives : $($DerniereErreur.Exception.Message)"
}

function Invoke-DTWImport {
    <#
    Lance DTW.exe en ligne de commande avec le scenario de production.
    Retourne $true si le code de sortie indique un succes, $false sinon.

    Verifie d'abord qu'aucune instance de DTW n'est deja ouverte manuellement
    (ex: Dan en train de l'utiliser) pour eviter tout conflit.
    #>
    $DejaOuvert = Get-Process -Name "DTW" -ErrorAction SilentlyContinue
    if ($DejaOuvert) {
        return @{ Succes = $false; Erreur = "DTW est deja ouvert manuellement (probablement en cours d'utilisation) -- synchronisation reportee au prochain passage." }
    }

    try {
        $Process = Start-Process -FilePath $Script:DTW_Exe `
            -ArgumentList "-s `"$Script:DTW_ScenarioXml`"" `
            -PassThru -WindowStyle Hidden

        $Exited = $Process.WaitForExit($Script:DTW_TimeoutSecondes * 1000)
        if (-not $Exited) {
            try { $Process.Kill() } catch {}
            return @{ Succes = $false; Erreur = "DTW.exe bloque (timeout $($Script:DTW_TimeoutSecondes) s, dialogue modal ?) - processus tue." }
        }

        if ($Process.ExitCode -eq 0) {
            Start-Sleep -Seconds 5
            return @{ Succes = $true; Erreur = $null }
        } else {
            Start-Sleep -Seconds 5
            return @{ Succes = $false; Erreur = "DTW a retourne le code de sortie $($Process.ExitCode)" }
        }
    } catch {
        return @{ Succes = $false; Erreur = $_.Exception.Message }
    }
}

function Get-CommandesAConfirmerSAP {
    param($Historique)

    if ($null -eq $Historique) { return @() }

    $Resultats = @()
    foreach ($Cle in $Historique.PSObject.Properties.Name) {
        $Entree = $Historique.$Cle

        $DejaSync = $false
        if ($Entree.PSObject.Properties.Name -contains 'syncSAP') {
            $DejaSync = [bool]$Entree.syncSAP
        }

        if ($Entree.statut -eq "OK" -and -not $DejaSync) {
            $Resultats += [PSCustomObject]@{
                Cle             = $Cle
                NumeroCommande  = $Entree.numeroCommande
            }
        }
    }

    return $Resultats
}

function Set-StatutSyncSAP {
    <#
    Met a jour le statut de synchronisation SAP pour une entree Firebase donnee.
    #>
    param(
        [Parameter(Mandatory)] [string]$Cle,
        [Parameter(Mandatory)] [bool]$Succes,
        [string]$MessageErreur = $null
    )

    $Url = "$Script:DTW_FirebaseUrl/gromec_vba/historique/$Cle.json"
    $Maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")

    $Body = @{
        syncSAP     = $Succes
        syncSAPDate = $Maintenant
    }
    if (-not $Succes -and $MessageErreur) {
        $Body["syncSAPErreur"] = $MessageErreur
    }

    try {
        Invoke-Firebase -Uri $Url -Method Patch -Body ($Body | ConvertTo-Json) -ContentType "application/json" | Out-Null
    } catch {
        Write-Warning "Invoke-SyncDTW : echec de la mise a jour du statut syncSAP pour '$Cle' : $($_.Exception.Message)"
    }
}

function Invoke-SyncDTW {
    param($Historique)
    $ACofirmer = Get-CommandesAConfirmerSAP -Historique $Historique

    if ($ACofirmer.Count -eq 0) {
        Write-Log "Invoke-SyncDTW : aucune commande conforme en attente de synchronisation SAP."
        return
    }

    Write-Log "Invoke-SyncDTW : $($ACofirmer.Count) commande(s) a synchroniser vers SAP."

    foreach ($Item in $ACofirmer) {
        Write-Log "  -> PO $($Item.NumeroCommande) (cle Firebase: $($Item.Cle))..."

        try {
            Write-FichierSourceDTW -DocNum $Item.NumeroCommande
        } catch {
            Write-Warning "     Echec de la generation du fichier source : $($_.Exception.Message)"
            Set-StatutSyncSAP -Cle $Item.Cle -Succes $false -MessageErreur "Echec generation fichier source : $($_.Exception.Message)"
            continue
        }

        $Resultat = Invoke-DTWImport

        if ($Resultat.Succes) {
            Write-Log "     OK - synchronise avec succes."
            Set-StatutSyncSAP -Cle $Item.Cle -Succes $true
        } elseif ($Resultat.Erreur -like "*deja ouvert manuellement*") {
            Write-Log "     DTW est occupe (ouvert manuellement) - synchronisation reportee, arret du traitement pour ce passage."
            return
        } else {
            Write-Warning "     ECHEC - $($Resultat.Erreur)"
            Set-StatutSyncSAP -Cle $Item.Cle -Succes $false -MessageErreur $Resultat.Erreur
        }
    }

    Write-Log "Invoke-SyncDTW : termine."
}

# =====================================================================
# PROGRAMME PRINCIPAL
# =====================================================================

$Script:AuditMode = $Audit.IsPresent
if ($Script:AuditMode) { Write-Host "`n[AUDIT] Mode audit actif -- trace complete des decisions Claude en cours...`n" -ForegroundColor Yellow }

# Mesure du temps de traitement d'un courriel. Sert a dimensionner un
# rattrapage (voir le panneau Rattrapage du dashboard) : sans chiffre reel,
# impossible d'estimer la duree d'un lot de courriels en attente.
$Script:ChronoDebut = Get-Date

try {
    $outlook = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace("MAPI")

    # Telecharge l'historique Firebase une seule fois pour toutes les syncs
    $historiqueCache = $null
    try {
        $historiqueCache = Invoke-Firebase -Uri "${FirebaseUrl}gromec_vba/historique.json" -TimeoutSec 15
    } catch {}

    Sync-ResolusVersOutlook $namespace $historiqueCache
    Sync-SuppressionsVersOutlook $namespace
    Sync-ReessaisManuels $namespace $historiqueCache

    $mail = $null

    if ($Interactive -or ($EntryID -eq "" -and -not $Force)) {
        # Mode interactif: choisir un courriel dans la Boite de reception
        $inbox = $namespace.GetDefaultFolder(6)  # olFolderInbox
        $items = $inbox.Items
        $items.Sort("[ReceivedTime]", $true)

        $liste = @()
        $compte = 0
        foreach ($item in $items) {
            if ($item.Class -ne 43) { continue }
            # PJ requise SAUF pour une reponse de relance (texte seul, pas de PDF)
            # ou un courriel dont le sujet contient un mot-cle de confirmation
            # (certains fournisseurs comme BMI envoient des confirmations en HTML sans PJ)
            if ($item.Attachments.Count -eq 0 -and -not (Test-EstReponseRelance $item) -and
                $item.Subject -notmatch '(?i)(confirmation|order.?ack|sales.?order|accus.+r.+ception)') { continue }
            $liste += [PSCustomObject]@{
                Sujet       = $item.Subject
                Expediteur  = $item.SenderName
                Recu        = $item.ReceivedTime
                EntryID     = $item.EntryID
                StoreID     = $item.Parent.StoreID
            }
            $compte++
            if ($compte -ge $Nombre) { break }
        }

        $choix = $liste | Out-GridView -Title "Choisissez un courriel a traiter (PJ requise, sauf reponses de relance) -- $Nombre derniers" -OutputMode Single
        if ($null -eq $choix) { exit 0 }

        $mail = $namespace.GetItemFromID($choix.EntryID, $choix.StoreID)
    } else {
        # Tentative 1 : GetItemFromID direct avec le StoreID fourni
        $mail = $null
        try { $mail = $namespace.GetItemFromID($EntryID, $StoreID) } catch { $mail = $null }

        # Tentative 2 : si null, iterer sur tous les stores Outlook (robustesse VBA/StoreID mismatch)
        if ($null -eq $mail) {
            Write-Log "INFO  GetItemFromID direct a echoue, tentative sur tous les stores..."
            foreach ($store in $namespace.Stores) {
                try {
                    $mail = $namespace.GetItemFromID($EntryID, $store.StoreID)
                    if ($null -ne $mail) {
                        Write-Log "INFO  Courriel trouve dans le store : $($store.DisplayName)"
                        break
                    }
                } catch { $mail = $null }
            }
        }
    }

    if ($null -eq $mail) {
        Write-Log "ERREUR  Courriel introuvable dans tous les stores Outlook (EntryID invalide ou courriel deplace/supprime)"
        Write-JournalEntry "" "ERREUR" "Courriel introuvable (EntryID invalide)"
        exit 1
    }

    Invoke-TraiterNouveauCourriel $namespace $mail $Force.IsPresent

    # NOTE: la synchronisation SAP via DTW (ConfirmPO) est geree exclusivement
    # par SyncDTW.ps1 dans sa boucle independante. L'appeler aussi ici causait
    # des lancements concurrents de DTW.exe (un par courriel traite) qui se
    # bloquaient mutuellement et redemarraient SyncDTW.ps1 en boucle.

} catch {
    Write-JournalEntry "" "ERREUR_FATALE" $_.Exception.Message
    if ($Script:AuditMode) { Write-Audit "ERREUR FATALE" $_.Exception.Message }
} finally {
    try {
        $dureeSec = [Math]::Round(((Get-Date) - $Script:ChronoDebut).TotalSeconds, 1)
        $sujetChrono = if ($mail) { $mail.Subject } else { "(courriel inconnu)" }
        Write-Log "INFO  Duree traitement : ${dureeSec}s -- $sujetChrono"
    } catch {}
    if ($Script:AuditMode) {
        $idAudit = if ($mail) { ($mail.SenderName -replace '[^a-zA-Z0-9]', '_') } else { "inconnu" }
        Save-AuditTrace $idAudit
    }
    if ($outlook) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null }
    [System.GC]::Collect()
    if ($Script:MutexVC) { try { $Script:MutexVC.ReleaseMutex() } catch {} }
}
