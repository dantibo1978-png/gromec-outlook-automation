# =============================================================================
# SyncDTW.ps1
# Tourne en arriere-plan sur le poste Windows.
# Poll Firebase toutes les 20s, detecte les flags dtw_copierPrix / dtw_copierQty
# poses par le dashboard web et applique les modifications via SAP DI API.
#
# Lancement (une seule instance, en arriere-plan) :
#   powershell -ExecutionPolicy Bypass -WindowStyle Hidden -File "U:\GromecOutlook\SyncDTW.ps1"
#
# Pour arreter : fermer la fenetre PowerShell ou tuer le processus.
# =============================================================================

# ── Auto-update depuis GitHub ─────────────────────────────────────────────────
$GitHubRawUrl = "https://raw.githubusercontent.com/dantibo1978-png/gromec-outlook-automation/main/SyncDTW.ps1"

function Update-ScriptSiNecessaire {
    try {
        $webClient = New-Object System.Net.WebClient
        $webClient.Encoding = [System.Text.Encoding]::UTF8
        $remoteContent = $webClient.DownloadString($GitHubRawUrl)
        $webClient.Dispose()
    } catch {
        return
    }

    if ([string]::IsNullOrWhiteSpace($remoteContent)) { return }

    $scriptPath = $PSCommandPath
    if ([string]::IsNullOrEmpty($scriptPath)) { return }

    try {
        $localContent = Get-Content -Path $scriptPath -Raw -Encoding UTF8
    } catch {
        return
    }

    $normLocal  = ($localContent  -replace "`r`n", "`n").Trim()
    $normRemote = ($remoteContent -replace "`r`n", "`n").Trim()

    if ($normLocal -eq $normRemote) { return }

    try {
        $utf8AvecBom = New-Object System.Text.UTF8Encoding($true)
        [System.IO.File]::WriteAllText($scriptPath, $remoteContent, $utf8AvecBom)
    } catch {
        return
    }

    Start-Process -FilePath "powershell.exe" -ArgumentList @(
        "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $scriptPath
    ) -WindowStyle Hidden
    exit 0
}

Update-ScriptSiNecessaire

# ── Configuration ─────────────────────────────────────────────────────────────
$FirebaseUrl        = "https://gromec-outlook-vba-default-rtdb.firebaseio.com"
$Script:FirebaseSecret = ""
$IntervalleSecondes = 20

# ── Configuration SAP DI API ─────────────────────────────────────────────────
$SAP_Server     = "NDB@hana:30013"
$SAP_DbType     = 9  # dst_HANADB
$SAP_UseTrusted = $false
$SAP_User       = ""
$SAP_Password   = ""
$SAP_DB_Test    = "SAP_GROMEC_20260430"
$SAP_DB_Prod    = "SAP_GROMEC_PROD"
try {
    $configPath = Join-Path (Split-Path $PSCommandPath) "config.json"
    if (Test-Path $configPath) {
        $cfgSAP = Get-Content $configPath -Raw | ConvertFrom-Json
        if ($cfgSAP.sap_user)     { $SAP_User     = [string]$cfgSAP.sap_user }
        if ($cfgSAP.sap_password) { $SAP_Password = [string]$cfgSAP.sap_password }
        if ($cfgSAP.sap_db_test)  { $SAP_DB_Test  = [string]$cfgSAP.sap_db_test }
        if ($cfgSAP.sap_db_prod)  { $SAP_DB_Prod  = [string]$cfgSAP.sap_db_prod }
        if ($cfgSAP.firebase_secret) { $Script:FirebaseSecret = [string]$cfgSAP.firebase_secret }
    }
} catch {}
$SAP_DB = $SAP_DB_Prod  # PROD par defaut — changer a $SAP_DB_Test pour tester

function Invoke-Firebase {
    param([string]$Uri, [string]$Method = 'Get', [string]$Body, [string]$ContentType, [int]$TimeoutSec = 15)
    if ($Script:FirebaseSecret) {
        $sep = if ($Uri -match '\?') { '&' } else { '?' }
        $Uri = "${Uri}${sep}auth=$($Script:FirebaseSecret)"
    }
    $params = @{ Uri = $Uri; Method = $Method; TimeoutSec = $TimeoutSec }
    if ($Body) { $params.Body = $Body }
    if ($ContentType) { $params.ContentType = $ContentType }
    Invoke-RestMethod @params
}
$Logo_Gromec        = "U:\GromecOutlook\logo_gromec.png"
$Temp_Dossier       = "U:\GromecOutlook\temp"
$DossierCachePO     = "U:\GromecOutlook\cache_po"  # meme cache que VerifierConfirmation.ps1 (Get-ItemsCommandeGromec)

# Parametres configurables charges depuis Firebase
$Script:ParamPurgeLogsJours       = 3
$Script:ParamPurgeHistoriqueJours = 2
$Script:ParamNomAcheteur          = "Daniel Thibault"
$Script:ParamAdresse1             = "1911 Rue des Outardes"
$Script:ParamAdresse2             = "Chicoutimi QC G7K 1C3"
$Script:ParamCourrielContact      = "DTHIBAULT@GROMEC.COM"
$Script:ParamTPS                  = 0.05
$Script:ParamTVQ                  = 0.09975
$Script:ParamActiverSyncShipDate  = $false  # SECURITE : desactive par defaut
$Script:ParamActiverEnvoiRelance  = $false  # SECURITE : desactive par defaut -- envoie de vrais courriels via Outlook
try {
    $repValeurs = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/parametres/valeurs.json" -Method Get -TimeoutSec 10
    if ($repValeurs) {
        if ($repValeurs.purge_logs_jours)         { $Script:ParamPurgeLogsJours       = [int]$repValeurs.purge_logs_jours }
        if ($repValeurs.purge_historique_jours)    { $Script:ParamPurgeHistoriqueJours = [int]$repValeurs.purge_historique_jours }
        if ($repValeurs.nom_acheteur)              { $Script:ParamNomAcheteur          = [string]$repValeurs.nom_acheteur }
        if ($repValeurs.adresse_ligne1)            { $Script:ParamAdresse1             = [string]$repValeurs.adresse_ligne1 }
        if ($repValeurs.adresse_ligne2)            { $Script:ParamAdresse2             = [string]$repValeurs.adresse_ligne2 }
        if ($repValeurs.courriel_contact)          { $Script:ParamCourrielContact      = [string]$repValeurs.courriel_contact }
        if ($repValeurs.tps)                       { $Script:ParamTPS                  = [double]$repValeurs.tps / 100.0 }
        if ($repValeurs.tvq)                       { $Script:ParamTVQ                  = [double]$repValeurs.tvq / 100.0 }
        if ($null -ne $repValeurs.activer_sync_shipdate) { $Script:ParamActiverSyncShipDate = [bool]$repValeurs.activer_sync_shipdate }
        if ($null -ne $repValeurs.activer_envoi_relance) { $Script:ParamActiverEnvoiRelance = [bool]$repValeurs.activer_envoi_relance }
    }
} catch {}
# ──────────────────────────────────────────────────────────────────────────────

# ── Fonctions SAP DI API ─────────────────────────────────────────────────────
# Constantes BoObjectTypes (fallback si l'assembly .NET n'est pas chargee)
$BO_Recordset      = 300
$BO_PurchaseOrders = 22
$BO_Items          = 4

# Convertit "3,30", "$3.30", "1 234,56", "1,234.56" en double (insensible a la culture)
function ConvertTo-Nombre {
    param($Texte)
    $t = ([string]$Texte).Trim() -replace '[\$€£\s ]', ''
    if ($t -eq '') { return $null }
    $iC = $t.LastIndexOf(','); $iP = $t.LastIndexOf('.')
    if ($iC -ge 0 -and $iP -ge 0) {
        if ($iC -gt $iP) { $t = $t.Replace('.', '').Replace(',', '.') } else { $t = $t.Replace(',', '') }
    } elseif ($iC -ge 0) {
        $t = $t.Replace(',', '.')
    }
    return [double]::Parse($t, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture)
}

function Format-SqlTexte {
    param($Texte)
    return ([string]$Texte) -replace "'", "''"
}

function Get-DocNumSecurise {
    param($DocNum)
    $d = ([string]$DocNum) -replace '[^\d]', ''
    if ($d -eq '') { throw "Numero de PO invalide : '$DocNum'" }
    return $d
}

function Clear-ComObjet {
    param($Objet)
    if ($null -ne $Objet) { try { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Objet) } catch {} }
}

function Connect-SAP {
    if ([string]::IsNullOrEmpty($SAP_User) -or [string]::IsNullOrEmpty($SAP_Password)) {
        throw "Credentials SAP manquants dans config.json (sap_user, sap_password)"
    }
    # Charger l'assembly .NET pour acceder aux enums SAPbobsCOM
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
    $company.Server       = $SAP_Server
    $company.DbServerType = $SAP_DbType
    $company.CompanyDB    = $SAP_DB
    $company.UserName     = $SAP_User
    $company.Password     = $SAP_Password
    $company.UseTrusted   = $SAP_UseTrusted
    $ret = $company.Connect()
    if ($ret -ne 0) {
        $errMsg = $company.GetLastErrorDescription()
        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($company)
        throw "Connexion SAP echouee ($ret) : $errMsg"
    }
    return $company
}

function Disconnect-SAP {
    param($Company)
    if ($null -eq $Company) { return }
    try { $Company.Disconnect() } catch {}
    try { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Company) } catch {}
}

function Get-DocEntryFromDocNum {
    param($Company, [string]$DocNum)
    $docNumSur = Get-DocNumSecurise $DocNum
    $rs = $Company.GetBusinessObject($BO_Recordset)
    try {
        $sql = "SELECT ""DocEntry"" FROM ""OPOR"" WHERE ""DocNum"" = $docNumSur"
        $null = [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, @($sql))
        $count = [System.__ComObject].InvokeMember("RecordCount", [System.Reflection.BindingFlags]::GetProperty, $null, $rs, $null)
        if ($count -eq 0) { throw "PO DocNum $docNumSur introuvable dans SAP" }
        $fields = [System.__ComObject].InvokeMember("Fields", [System.Reflection.BindingFlags]::GetProperty, $null, $rs, $null)
        $field = [System.__ComObject].InvokeMember("Item", [System.Reflection.BindingFlags]::InvokeMethod, $null, $fields, @("DocEntry"))
        $val = [System.__ComObject].InvokeMember("Value", [System.Reflection.BindingFlags]::GetProperty, $null, $field, $null)
        return [int]$val
    } finally {
        Clear-ComObjet $rs
    }
}

function Update-POLines {
    param($Company, [int]$DocEntry, [array]$Articles, [bool]$CopierPrix, [bool]$CopierQty)
    $oPO = $Company.GetBusinessObject($BO_PurchaseOrders)
    try {
        if (-not $oPO.GetByKey($DocEntry)) {
            throw "Impossible de charger PO DocEntry $DocEntry : $($Company.GetLastErrorDescription())"
        }
        $nbLignes = $oPO.Lines.Count
        $modifie = $false
        foreach ($a in $Articles) {
            $lineNum = [int]$a.sapLigne - 1  # 0-indexed
            if ($lineNum -lt 0 -or $lineNum -ge $nbLignes) {
                throw "Ligne $($a.sapLigne) hors limites (le PO a $nbLignes ligne(s))"
            }
            $oPO.Lines.SetCurrentLine($lineNum)
            if ($CopierPrix) {
                $prix = if ($a.pdfPrix -and [double]$a.pdfPrix -gt 0) { [double]$a.pdfPrix } else { [double]$a.sapPrix }
                $oPO.Lines.UnitPrice = [math]::Round($prix, 4)
                $modifie = $true
            }
            if ($CopierQty) {
                $qty = if ($a.pdfQty -and [double]$a.pdfQty -gt 0) { [double]$a.pdfQty } else { [double]$a.sapQty }
                $oPO.Lines.Quantity = $qty
                $modifie = $true
            }
        }
        if ($modifie) {
            $ret = $oPO.Update()
            if ($ret -ne 0) { throw "Erreur Update PO lignes : $($Company.GetLastErrorDescription())" }
        }
    } finally {
        Clear-ComObjet $oPO
    }
}

# Positionne la ligne de prix $NumListe sur l'objet Items ; retourne $true si trouvee
function Select-LignePrix {
    param($Item, [int]$NumListe)
    $nb = $Item.PriceList.Count
    for ($i = 0; $i -lt $nb; $i++) {
        $Item.PriceList.SetCurrentLine($i)
        if ($Item.PriceList.PriceList -eq $NumListe) { return $true }
    }
    return $false
}

function Update-PriceList2 {
    param($Company, [array]$Articles)
    $erreurs = @()
    foreach ($a in $Articles) {
        $itemCode = ($a.sapArticle -replace '^0+', '')
        if ($itemCode -eq '') { $itemCode = $a.sapArticle }
        $prix = if ($a.pdfPrix -and [double]$a.pdfPrix -gt 0) { [double]$a.pdfPrix } else { [double]$a.sapPrix }

        $oItem = $Company.GetBusinessObject($BO_Items)
        try {
            if (-not $oItem.GetByKey($itemCode)) { $erreurs += "Article $itemCode introuvable"; continue }
            if (-not (Select-LignePrix -Item $oItem -NumListe 2)) { $erreurs += "Liste 2 introuvable pour $itemCode"; continue }
            $oItem.PriceList.Price = [math]::Round($prix, 4)
            $oItem.PriceList.Currency = '$'
            $ret = $oItem.Update()
            if ($ret -ne 0) { $erreurs += "Erreur Update $itemCode : $($Company.GetLastErrorDescription())" }
        } catch {
            $erreurs += "Erreur $itemCode : $($_.Exception.Message)"
        } finally {
            Clear-ComObjet $oItem
        }
    }
    if ($erreurs.Count -gt 0) {
        throw "Erreur(s) Price List 2 : $($erreurs -join ' | ')"
    }
}

function Set-ConfirmPO {
    param($Company, [int]$DocEntry)
    $oPO = $Company.GetBusinessObject($BO_PurchaseOrders)
    try {
        if (-not $oPO.GetByKey($DocEntry)) {
            throw "Impossible de charger PO DocEntry $DocEntry : $($Company.GetLastErrorDescription())"
        }
        $oPO.UserFields.Fields.Item("U_NWR_ConfirmPO").Value = "Y"
        $ret = $oPO.Update()
        if ($ret -ne 0) { throw "Erreur ConfirmPO : $($Company.GetLastErrorDescription())" }
    } finally {
        Clear-ComObjet $oPO
    }
}

function New-PORevisionDraft {
    param($Company, [int]$DocEntry, [string]$DocNum)
    $outlook = $null
    $mail = $null
    $pdfPath = $null
    try {
        # Generer le PDF du bon de commande via DI API
        $oPO = $Company.GetBusinessObject($BO_PurchaseOrders)
        if (-not $oPO.GetByKey($DocEntry)) {
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($oPO)
            Write-Log "WARN  Impossible de charger PO pour PDF (DocEntry $DocEntry)"
            return
        }
        $pdfPath = Join-Path $Temp_Dossier "PO_${DocNum}_revision.pdf"
        if (-not (Test-Path $Temp_Dossier)) { New-Item -ItemType Directory -Path $Temp_Dossier -Force | Out-Null }
        # PrintDocument: genere le layout par defaut du PO en PDF
        $oPO.SaveDraftToFile($pdfPath)
        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($oPO)
    } catch {
        Write-Log "WARN  Impossible de generer le PDF du PO $DocNum : $($_.Exception.Message)"
        # Continuer quand meme — creer le brouillon sans piece jointe
        $pdfPath = $null
    }

    try {
        $outlook = Get-OutlookInstance
        if (-not $outlook) { Write-Log "WARN  Outlook non disponible pour brouillon PO $DocNum"; return }
        $mail = $outlook.CreateItem(0)  # olMailItem
        $mail.Subject = "Revision - PO $DocNum"
        $mail.Body = "Bon de commande $DocNum revise suite a correction de prix."
        if ($pdfPath -and (Test-Path $pdfPath)) {
            $null = $mail.Attachments.Add($pdfPath)
        }
        $mail.Save()  # Sauvegarde dans Brouillons
        Write-Log "INFO  Brouillon Outlook cree : Revision - PO $DocNum"
    } catch {
        Write-Log "WARN  Impossible de creer le brouillon Outlook pour PO $DocNum : $($_.Exception.Message)"
    } finally {
        if ($mail) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) | Out-Null } catch {} }
        if ($pdfPath -and (Test-Path $pdfPath)) { Remove-Item $pdfPath -Force -ErrorAction SilentlyContinue }
    }
}

function Update-ItemPriceLists {
    param($Company, [string]$Contenu)
    $lignes = $Contenu -split "`r?`n" | Where-Object { $_ -ne '' }
    if ($lignes.Count -lt 3) { throw "Contenu prix vide ou invalide" }
    $erreurs = @()
    for ($r = 2; $r -lt $lignes.Count; $r++) {
        $cols = $lignes[$r] -split "`t"
        if ($cols.Count -lt 3) { continue }
        $itemCode = $cols[0].Trim()
        if ([string]::IsNullOrEmpty($itemCode)) { continue }
        try {
            $plNum    = if ($cols[2].Trim() -ne '') { [int](ConvertTo-Nombre $cols[2]) } else { -1 }
            $prix     = if ($cols.Count -gt 3) { ConvertTo-Nombre $cols[3] } else { $null }
            $currency = if ($cols.Count -gt 4) { $cols[4].Trim() } else { '' }
            $baseList = if ($cols.Count -gt 5 -and $cols[5].Trim() -ne '') { [int](ConvertTo-Nombre $cols[5]) } else { $null }
            $factor   = if ($cols.Count -gt 6) { ConvertTo-Nombre $cols[6] } else { $null }
        } catch {
            $erreurs += "Ligne $($r + 1) ($itemCode) : valeur numerique invalide"
            continue
        }
        if ($plNum -eq -1) { continue }

        $oItem = $Company.GetBusinessObject($BO_Items)
        try {
            if (-not $oItem.GetByKey($itemCode)) { $erreurs += "Article $itemCode introuvable"; continue }
            if (-not (Select-LignePrix -Item $oItem -NumListe $plNum)) { $erreurs += "Liste $plNum introuvable pour $itemCode"; continue }
            if ($null -ne $baseList -and $null -ne $factor) {
                $oItem.PriceList.BasePriceList = $baseList
                $oItem.PriceList.Factor = [math]::Round($factor, 6)
            } elseif ($null -ne $prix) {
                $oItem.PriceList.Price = [math]::Round($prix, 4)
                if ($currency -ne '') { $oItem.PriceList.Currency = $currency }
            }
            $ret = $oItem.Update()
            if ($ret -ne 0) { $erreurs += "Erreur Update $itemCode liste $plNum : $($Company.GetLastErrorDescription())" }
        } catch {
            $erreurs += "Erreur $itemCode liste $plNum : $($_.Exception.Message)"
        } finally {
            Clear-ComObjet $oItem
        }
    }
    if ($erreurs.Count -gt 0) { throw "Erreur(s) prix : $($erreurs -join ' | ')" }
}

function Update-SpecialPrices {
    param($Company, [string]$ContenuHeader, [string]$ContenuLines)
    $headerRows = $ContenuHeader -split "`r?`n" | Where-Object { $_ -ne '' }
    $lineRows   = $ContenuLines  -split "`r?`n" | Where-Object { $_ -ne '' }
    if ($headerRows.Count -lt 3 -or $lineRows.Count -lt 3) { throw "Contenu prix speciaux vide ou invalide" }

    $headerCols = ($headerRows[0] -split "`t")
    $lineCols   = ($lineRows[0] -split "`t")

    $erreurs = @()
    $rs = $Company.GetBusinessObject($BO_Recordset)

    for ($r = 2; $r -lt $lineRows.Count; $r++) {
        $cols = $lineRows[$r] -split "`t"
        if ($cols.Count -lt 3) { continue }
        try {
            $cardCodeBrut = $cols[0].Trim()
            $itemCodeBrut = $cols[1].Trim()
            if ([string]::IsNullOrEmpty($cardCodeBrut) -or [string]::IsNullOrEmpty($itemCodeBrut)) { continue }
            $prix = ConvertTo-Nombre $cols[2]
            if ($null -eq $prix) { continue }
            $cardCode = Format-SqlTexte $cardCodeBrut
            $itemCode = Format-SqlTexte $itemCodeBrut
            $prix = $prix.ToString([System.Globalization.CultureInfo]::InvariantCulture)

            $sqlCheck = "SELECT COUNT(*) AS ""CNT"" FROM ""OSPP"" WHERE ""CardCode"" = '$cardCode' AND ""ItemCode"" = '$itemCode'"
            [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, @($sqlCheck))
            $flds = [System.__ComObject].InvokeMember("Fields", [System.Reflection.BindingFlags]::GetProperty, $null, $rs, $null)
            $fld  = [System.__ComObject].InvokeMember("Item", [System.Reflection.BindingFlags]::InvokeMethod, $null, $flds, @("CNT"))
            $cnt  = [int][System.__ComObject].InvokeMember("Value", [System.Reflection.BindingFlags]::GetProperty, $null, $fld, $null)

            if ($cnt -gt 0) {
                $sqlUpd = "UPDATE ""OSPP"" SET ""Price"" = $prix WHERE ""CardCode"" = '$cardCode' AND ""ItemCode"" = '$itemCode'"
                [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, @($sqlUpd))
            } else {
                $sqlIns = "INSERT INTO ""OSPP"" (""CardCode"", ""ItemCode"", ""Price"") VALUES ('$cardCode', '$itemCode', $prix)"
                [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, @($sqlIns))
            }
        } catch {
            $erreurs += "$($cols[0].Trim())/$($cols[1].Trim()) : $($_.Exception.Message)"
        }
    }
    Clear-ComObjet $rs
    if ($erreurs.Count -gt 0) { throw "Erreur(s) prix speciaux : $($erreurs -join ' | ')" }
}

function Update-ItemLeadTimes {
    param($Company, [array]$Items)
    $erreurs = @()
    foreach ($item in $Items) {
        $itemCode = [string]$item.ItemCode
        if ($itemCode -eq '') { continue }
        $oItem = $Company.GetBusinessObject($BO_Items)
        try {
            $leadTime = [int]$item.LeadTime
            if (-not $oItem.GetByKey($itemCode)) { $erreurs += "Article $itemCode introuvable"; continue }
            $oItem.PlanningData.PlanningSystem = 0
            $oItem.PlanningData.Procurement = 1
            $oItem.PlanningData.OrderInterval = $leadTime
            $ret = $oItem.Update()
            if ($ret -ne 0) { $erreurs += "Erreur $itemCode : $($Company.GetLastErrorDescription())" }
        } catch {
            $erreurs += "Erreur $itemCode : $($_.Exception.Message)"
        } finally {
            Clear-ComObjet $oItem
        }
    }
    if ($erreurs.Count -gt 0) { throw "Erreur(s) LeadTime : $($erreurs -join ' | ')" }
}

function Update-POShipDates {
    param($Company, [string]$DocNum, [string]$DateLivraison, [array]$LignesPO)
    [int]$docEntry = Get-DocEntryFromDocNum -Company $Company -DocNum $DocNum
    $oPO = $Company.GetBusinessObject($BO_PurchaseOrders)
    try {
        if (-not $oPO.GetByKey($docEntry)) {
            throw "Impossible de charger PO DocEntry $docEntry : $($Company.GetLastErrorDescription())"
        }
        $nbLignes = $oPO.Lines.Count
        foreach ($ln in $LignesPO) {
            $lineNum = [int]$ln - 1
            if ($lineNum -lt 0 -or $lineNum -ge $nbLignes) { continue }
            $oPO.Lines.SetCurrentLine($lineNum)
            $oPO.Lines.ShipDate = $DateLivraison
        }
        $ret = $oPO.Update()
        if ($ret -ne 0) { throw "Erreur Update ShipDate PO $DocNum : $($Company.GetLastErrorDescription())" }
    } finally {
        Clear-ComObjet $oPO
    }
}

function Update-ItemFullbox {
    param($Company, [string]$Contenu)
    $lignes = $Contenu -split "`r?`n" | Where-Object { $_ -ne '' }
    if ($lignes.Count -lt 3) { throw "Contenu fullbox vide ou invalide" }
    $headers = $lignes[0] -split "`t"
    $colItemCode = -1; $colPurPack = -1; $colQryGroup = -1; $colQryGroup2 = -1; $colNwrType = -1; $colMinStock = -1; $colSuppCatNum = -1; $colPrixListe2 = -1; $colFrozen = -1; $colInfoVendeur = -1
    for ($c = 0; $c -lt $headers.Count; $c++) {
        $h = $headers[$c].Trim()
        if ($h -eq 'ItemCode') { $colItemCode = $c }
        if ($h -like '*PurPackUn*' -or $h -like '*PurchaseQtyPerPack*') { $colPurPack = $c }
        if ($h -like '*Properties26*' -or ($h -like '*QryGroup26*')) { $colQryGroup = $c }
        if ($h -like '*Properties2' -or $h -eq 'QryGroup2') { $colQryGroup2 = $c }
        if ($h -like '*U_NWR_Type*') { $colNwrType = $c }
        if ($h -like '*MinStock*') { $colMinStock = $c }
        if ($h -like '*SuppCatNum*') { $colSuppCatNum = $c }
        if ($h -like '*PrixListe2*' -or $h -like '*PriceList2*') { $colPrixListe2 = $c }
        if ($h -eq 'Frozen') { $colFrozen = $c }
        if ($h -eq 'InfoVendeur') { $colInfoVendeur = $c }
    }
    Write-Host "  Fullbox headers ($($headers.Count)): $($headers -join ' | ')"
    Write-Host "  Fullbox colonnes: ItemCode=$colItemCode PurPack=$colPurPack Frozen=$colFrozen InfoVendeur=$colInfoVendeur"
    if ($colItemCode -lt 0) { throw "Colonne ItemCode introuvable dans contenu fullbox" }

    $erreurs = @()
    for ($r = 2; $r -lt $lignes.Count; $r++) {
        $cols = $lignes[$r] -split "`t"
        if ($cols.Count -le $colItemCode) { continue }
        $itemCode = $cols[$colItemCode].Trim()
        if ([string]::IsNullOrEmpty($itemCode)) { continue }
        $escapedCode = $itemCode -replace "'","''"

        $sets = @()
        if ($colPurPack -ge 0 -and $cols.Count -gt $colPurPack -and $cols[$colPurPack].Trim() -ne '') {
            try {
                $sets += """PurPackUn"" = $((ConvertTo-Nombre $cols[$colPurPack]).ToString([System.Globalization.CultureInfo]::InvariantCulture))"
            } catch { $erreurs += "PurPackUn invalide pour $itemCode" }
        }
        if ($colQryGroup -ge 0 -and $cols.Count -gt $colQryGroup -and $cols[$colQryGroup].Trim() -ne '') {
            $val = $cols[$colQryGroup].Trim()
            $qryVal = if ($val -eq 'Y' -or $val -eq '1') { "'Y'" } else { "'N'" }
            $sets += """QryGroup26"" = $qryVal"
        }
        if ($colQryGroup2 -ge 0 -and $cols.Count -gt $colQryGroup2 -and $cols[$colQryGroup2].Trim() -ne '') {
            $val = $cols[$colQryGroup2].Trim()
            $qryVal = if ($val -eq 'Y' -or $val -eq '1') { "'Y'" } else { "'N'" }
            $sets += """QryGroup2"" = $qryVal"
        }
        if ($colNwrType -ge 0 -and $cols.Count -gt $colNwrType -and $cols[$colNwrType].Trim() -ne '') {
            $nwr = Format-SqlTexte $cols[$colNwrType].Trim()
            $sets += """U_NWR_Type"" = '$nwr'"
        }
        if ($colSuppCatNum -ge 0 -and $cols.Count -gt $colSuppCatNum -and $cols[$colSuppCatNum].Trim() -ne '') {
            $scn = $cols[$colSuppCatNum].Trim() -replace "'","''"
            $sets += """SuppCatNum"" = '$scn'"
        }
        if ($sets.Count -gt 0) {
            $sql = "UPDATE ""OITM"" SET $($sets -join ', ') WHERE ""ItemCode"" = '$escapedCode'"
            $rs = $Company.GetBusinessObject($BO_Recordset)
            try {
                $null = [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, @($sql))
            } catch {
                $erreurs += "Erreur OITM $itemCode : $($_.Exception.Message)"
            }
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($rs)
        }

        $minVal = $null
        if ($colMinStock -ge 0 -and $cols.Count -gt $colMinStock -and $cols[$colMinStock].Trim() -ne '') {
            try { $minVal = (ConvertTo-Nombre $cols[$colMinStock]).ToString([System.Globalization.CultureInfo]::InvariantCulture) }
            catch { $erreurs += "MinStock invalide pour $itemCode" }
        }
        if ($null -ne $minVal) {
            $sqlW = "UPDATE ""OITW"" SET ""MinStock"" = $minVal WHERE ""ItemCode"" = '$escapedCode' AND ""WhsCode"" = '10'"
            $rsW = $Company.GetBusinessObject($BO_Recordset)
            try {
                $null = [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rsW, @($sqlW))
            } catch {
                $erreurs += "Erreur MinStock $itemCode : $($_.Exception.Message)"
            }
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($rsW)
        }

        $prixVal = $null
        if ($colPrixListe2 -ge 0 -and $cols.Count -gt $colPrixListe2 -and $cols[$colPrixListe2].Trim() -ne '') {
            try { $prixVal = (ConvertTo-Nombre $cols[$colPrixListe2]).ToString([System.Globalization.CultureInfo]::InvariantCulture) }
            catch { $erreurs += "PrixListe2 invalide pour $itemCode" }
        }
        if ($null -ne $prixVal) {
            $sqlP = "UPDATE ""ITM1"" SET ""Price"" = $prixVal WHERE ""ItemCode"" = '$escapedCode' AND ""PriceList"" = 2"
            $rsP = $Company.GetBusinessObject($BO_Recordset)
            try {
                $null = [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rsP, @($sqlP))
            } catch {
                $erreurs += "Erreur PrixListe2 $itemCode : $($_.Exception.Message)"
            }
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($rsP)
        }

        if ($colFrozen -ge 0 -and $cols.Count -gt $colFrozen -and $cols[$colFrozen].Trim() -ne '') {
            $frz = $cols[$colFrozen].Trim()
            $oItem = $Company.GetBusinessObject($BO_Items)
            try {
                if ($oItem.GetByKey($itemCode)) {
                    if ($frz -eq 'tYES') {
                        $oItem.Frozen = 1
                        $oItem.Valid = 0
                    } else {
                        $oItem.Frozen = 0
                        $oItem.Valid = 1
                    }
                    $ret = $oItem.Update()
                    if ($ret -ne 0) {
                        $erreurs += "Erreur Frozen $itemCode : $($Company.GetLastErrorDescription())"
                    }
                } else {
                    $erreurs += "Frozen: article $itemCode introuvable"
                }
            } catch {
                $erreurs += "Erreur Frozen $itemCode : $($_.Exception.Message)"
            }
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($oItem)
        }

        if ($colInfoVendeur -ge 0 -and $cols.Count -gt $colInfoVendeur -and $cols[$colInfoVendeur].Trim() -ne '') {
            $infoV = $cols[$colInfoVendeur].Trim()
            if ($infoV.Length -gt 100) { $infoV = $infoV.Substring(0, 100) }
            $oItem2 = $Company.GetBusinessObject($BO_Items)
            try {
                $gbk = $oItem2.GetByKey($itemCode)
                Write-Host "  InfoVendeur: GetByKey($itemCode) = $gbk"
                if ($gbk) {
                    $uf = $oItem2.UserFields
                    $ufields = $uf.Fields
                    $ufield = $ufields.Item('U_ATL_InfoVendeur')
                    Write-Host "  InfoVendeur: ancienne valeur = '$($ufield.Value)'"
                    $ufield.Value = $infoV
                    Write-Host "  InfoVendeur: nouvelle valeur = '$infoV'"
                    $ret2 = $oItem2.Update()
                    Write-Host "  InfoVendeur: Update() retourne $ret2"
                    if ($ret2 -ne 0) {
                        $errMsg = $Company.GetLastErrorDescription()
                        Write-Host "  InfoVendeur: ERREUR = $errMsg"
                        $erreurs += "Erreur InfoVendeur $itemCode : $errMsg"
                    }
                } else {
                    $erreurs += "InfoVendeur: article $itemCode introuvable"
                }
            } catch {
                Write-Host "  InfoVendeur: EXCEPTION = $($_.Exception.Message)"
                $erreurs += "Erreur InfoVendeur $itemCode : $($_.Exception.Message)"
            }
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($oItem2)
        }
    }
    if ($erreurs.Count -gt 0) { throw "Erreur(s) Fullbox : $($erreurs -join ' | ')" }
}

# ── Fin fonctions SAP DI API ─────────────────────────────────────────────────

$Script:LogBuffer = [System.Collections.ArrayList]::new()
$Script:DernierFlushLogs = Get-Date
$Script:DernierHeartbeat = [datetime]::MinValue
$Script:VersionSync = "PR146"

function Write-Log {
    param([string]$Message, [string]$Cle = "", [string]$BC = "")
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    Write-Host "[$ts] $Message"
    $niveau = if ($Message -like "ERREUR*") { "erreur" } elseif ($Message -like "WARN*") { "warn" } else { "info" }
    $entry = @{ ts = $ts; msg = $Message; niveau = $niveau; source = "SyncDTW" }
    if ($Cle -ne "") { $entry["cle"] = $Cle }
    if ($BC -ne "")  { $entry["bc"]  = $BC }
    [void]$Script:LogBuffer.Add($entry)
    if ($niveau -eq "erreur") { Flush-Logs }
}

function Flush-Logs {
    if ($Script:LogBuffer.Count -eq 0) { return }
    try {
        $batch = @{}
        foreach ($e in $Script:LogBuffer) {
            $k = (Get-Date).ToString("yyyyMMddHHmmss") + "_" + (New-Guid).ToString("N").Substring(0,8)
            $batch[$k] = $e
        }
        $jsonStr = ($batch | ConvertTo-Json -Compress -Depth 3)
        $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/logs.json" -Method Patch -Body $jsonStr -ContentType "application/json; charset=utf-8" -TimeoutSec 5
        $Script:LogBuffer.Clear()
    } catch {
        Write-Host "[FLUSH-LOGS ERREUR] $($_.Exception.Message)"
        # Firebase injoignable longtemps : ne pas laisser le buffer grossir sans fin
        if ($Script:LogBuffer.Count -gt 2000) {
            $Script:LogBuffer.RemoveRange(0, $Script:LogBuffer.Count - 1000)
        }
    }
    $Script:DernierFlushLogs = Get-Date
}

function Invoke-PurgeVieuxLogs {
    # Supprime les entrees de gromec_vba/logs de plus de 3 jours pour limiter
    # la taille du noeud (et donc la bande passante Firebase consommee par
    # le dashboard qui relit ce noeud regulierement).
    try {
        $cutoff = (Get-Date).AddDays(-$Script:ParamPurgeLogsJours).ToString("yyyy-MM-dd HH:mm:ss")
        $logs = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/logs.json?orderBy=%22ts%22&endAt=%22$cutoff%22" -Method Get -TimeoutSec 20
        if ($null -eq $logs -or $logs -eq "null") { return }
        # Suppression groupee : un PATCH avec des valeurs null efface les cles
        # (1 requete par lot de 200 au lieu d'1 requete par entree)
        $cles = @($logs.PSObject.Properties.Name)
        $nb = 0
        for ($i = 0; $i -lt $cles.Count; $i += 200) {
            $lot = @{}
            foreach ($c in $cles[$i..([Math]::Min($i + 199, $cles.Count - 1))]) { $lot[$c] = $null }
            $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/logs.json" -Method Patch -Body ($lot | ConvertTo-Json -Compress) -ContentType "application/json" -TimeoutSec 20
            $nb += $lot.Count
        }
        if ($nb -gt 0) { Write-Log "INFO  Purge logs : $nb entree(s) de plus de $($Script:ParamPurgeLogsJours) jours supprimee(s)." }
    } catch {}
}

function Invoke-PurgeHistoriqueTraite {
    param($Historique)
    if ($null -eq $Historique) { return }
    try {
        $cutoff = (Get-Date).AddDays(-$Script:ParamPurgeHistoriqueJours)
        $nb = 0
        foreach ($cle in $Historique.PSObject.Properties.Name) {
            $entree = $Historique.$cle
            $dateEntree = $null
            try { $dateEntree = [datetime]::Parse($entree.date) } catch { continue }
            if ($dateEntree -gt $cutoff) { continue }

            $traite = $false
            if ($entree.statut -eq 'OK' -or $entree.statut -eq 'OK_PARTIEL') { $traite = $true }
            if ($entree.resolu -eq $true) { $traite = $true }
            if ($entree.statut -eq 'NON_APPARIE' -and $entree.resolu -eq $true) { $traite = $true }

            if ($traite) {
                $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$cle.json" -Method Delete -TimeoutSec 10
                $nb++
            }
        }
        if ($nb -gt 0) { Write-Log "INFO  Purge historique : $nb entree(s) traitee(s) de plus de $($Script:ParamPurgeHistoriqueJours) jour(s) supprimee(s)." }
    } catch {}
}

function Get-Historique {
    try {
        $rep = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique.json" -Method Get -TimeoutSec 15
        return $rep
    } catch {
        Write-Log "WARN  Impossible de lire Firebase : $($_.Exception.Message)"
        return $null
    }
}

function Get-HistoriqueActif {
    try {
        $rep = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique.json?orderBy=%22actionRequise%22&equalTo=true" -Method Get -TimeoutSec 15
        return $rep
    } catch {
        Write-Log "WARN  Impossible de lire Firebase (actif) : $($_.Exception.Message)"
        return $null
    }
}

function Set-StatutDTW {
    param(
        [string]$Cle,
        [string]$Statut,        # 'ok' | 'erreur'
        [string]$Erreur = $null
    )
    $Maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
    $body = @{
        dtw_statut         = $Statut
        dtw_traiteLe       = $Maintenant
        dtw_copierPrix     = $false
        dtw_copierQty      = $false
    }
    if ($Statut -eq 'ok') {
        $body["statut"]  = "OK"
        $body["confirme"] = $true
        $body["confirme_le"] = $Maintenant
    }
    if ($Erreur) { $body["dtw_erreur"] = $Erreur }

    try {
        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$Cle.json" `
            -Method Patch `
            -Body ($body | ConvertTo-Json -Compress) `
            -ContentType "application/json" `
            -TimeoutSec 15
    } catch {
        Write-Log "WARN  Impossible de mettre a jour Firebase pour '$Cle' : $($_.Exception.Message)"
    }
}

function Invoke-EnvoiRelancesAutomatiques {
    <#
    Envoie via Outlook les relances fournisseur mises en file par l'onglet
    outils/relance-fournisseur.html (gromec_vba/relance_auto, statut "attente").
    Integre ici (plutot que dans RelanceFournisseur.ps1 uniquement) pour que
    l'envoi automatique profite du meme mecanisme de demarrage que SyncDTW.ps1,
    sans devoir configurer une deuxieme tache planifiee.
    SECURITE : n'envoie RIEN tant que $Outlook est $null (voir
    $Script:ParamActiverEnvoiRelance, desactive par defaut).
    #>
    param($Outlook)
    if ($null -eq $Outlook) { return }

    $file = $null
    try {
        $file = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/relance_auto.json" -Method Get -TimeoutSec 15
    } catch {
        Write-Log "WARN  Impossible de lire la file relance_auto : $($_.Exception.Message)"
        return
    }
    if ($null -eq $file -or $file -eq "null") { return }

    $jobs = @($file.PSObject.Properties | Where-Object { $_.Value.statut -eq "attente" })
    if ($jobs.Count -eq 0) { return }

    Write-Log "INFO  $($jobs.Count) relance(s) en attente d'envoi."

    foreach ($jobProp in $jobs) {
        $cle = $jobProp.Name
        $job = $jobProp.Value
        $dest = $job.email

        if (-not $dest) {
            Write-Log "AVERT Relance auto '$cle' sans courriel destinataire -- ignoree."
            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/relance_auto/$cle.json" -Method Patch `
                -Body '{"statut":"erreur","erreur":"Pas de courriel destinataire"}' -ContentType "application/json" -TimeoutSec 5
            continue
        }

        $cheminPdf = $null
        try {
            $bytes = [Convert]::FromBase64String($job.pdfBase64)
            $nomPdf = if ($job.pdfNom) { $job.pdfNom } else { "Relance_$cle.pdf" }
            $cheminPdf = Join-Path $env:TEMP "relance_$([guid]::NewGuid().ToString('N').Substring(0,8))_$nomPdf"
            [System.IO.File]::WriteAllBytes($cheminPdf, $bytes)
        } catch {
            Write-Log "ERREUR Relance auto '$cle' : PDF invalide : $($_.Exception.Message)"
            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/relance_auto/$cle.json" -Method Patch `
                -Body (@{ statut = 'erreur'; erreur = "PDF invalide : $($_.Exception.Message)" } | ConvertTo-Json -Compress) `
                -ContentType "application/json" -TimeoutSec 5
            continue
        }

        $mail = $null
        try {
            $mail = $Outlook.CreateItem(0)  # olMailItem
            $mail.To = $dest
            $mail.Subject = $job.subject
            $mail.Body = $job.body
            if (Test-Path $cheminPdf) { $mail.Attachments.Add($cheminPdf) | Out-Null }
            $mail.Send()

            Write-Log "INFO  Relance envoyee a '$($job.fournisseur)' <$dest> (BC: $($job.orders -join ', '))."
            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/relance_auto/$cle.json" -Method Patch `
                -Body (@{ statut = 'envoye'; dateTraitement = (Get-Date).ToString('o') } | ConvertTo-Json -Compress) `
                -ContentType "application/json" -TimeoutSec 5

            # Miroir de markRelance() cote web : incrementer le compteur de relance
            $actuel = $null
            try { $actuel = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/relance_log/$cle.json" -Method Get -TimeoutSec 10 } catch {}
            $count = if ($actuel -and $actuel.count) { [int]$actuel.count } else { 0 }
            $nouveauLog = @{ count = $count + 1; lastSent = (Get-Date).ToString('o'); escalade = $false } | ConvertTo-Json -Compress
            $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/relance_log/$cle.json" -Method Put -Body $nouveauLog -ContentType "application/json" -TimeoutSec 15
        } catch {
            Write-Log "ERREUR Relance auto '$cle' : echec envoi Outlook : $($_.Exception.Message)"
            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/relance_auto/$cle.json" -Method Patch `
                -Body (@{ statut = 'erreur'; erreur = $_.Exception.Message } | ConvertTo-Json -Compress) `
                -ContentType "application/json" -TimeoutSec 5
        } finally {
            if ($mail) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) | Out-Null } catch {} }
            if ($cheminPdf -and (Test-Path $cheminPdf)) { Remove-Item $cheminPdf -Force -ErrorAction SilentlyContinue }
        }
    }
}

function Invoke-TraiterEntree {
    param(
        [string]$Cle,
        [object]$Entree
    )

    # Relire l'entree fraiche depuis Firebase pour avoir dtw_lignesCochees a jour
    try {
        $EntreeFraiche = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$Cle.json" -Method Get -TimeoutSec 10
        if ($null -ne $EntreeFraiche) { $Entree = $EntreeFraiche }
    } catch {
        Write-Log "WARN  Impossible de relire l'entree fraiche, utilisation du cache."
    }

    # Verifier que l'entree est en attente ou coincee en cours (evite double-traitement sauf recovery)
    if ($Entree.dtw_statut -ne 'en_attente' -and $Entree.dtw_statut -ne 'en_cours') {
        Write-Log "INFO  Entree $Cle deja traitee (statut=$($Entree.dtw_statut)) - abandon."
        return
    }
    if ($Entree.dtw_statut -eq 'en_cours') {
        Write-Log "INFO  Entree $Cle coincee en_cours - nouvelle tentative."
    }

    # Marquer immediatement comme en cours pour eviter double-traitement
    try {
        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$Cle.json" `
            -Method Patch `
            -Body '{"dtw_statut":"en_cours"}' `
            -ContentType "application/json" `
            -TimeoutSec 10
    } catch {}

    $copierPrix     = [bool]$Entree.dtw_copierPrix
    $copierQty      = [bool]$Entree.dtw_copierQty
    $docNum         = $Entree.numeroCommande
    $articlesTotal  = @($Entree.articles)

    # Filtrer selon les lignes cochees (si dtw_lignesCochees est fourni par le dashboard)
    $lignesCochees = @()
    if ($null -ne $Entree.dtw_lignesCochees) {
        try {
            $lignesCochees = @($Entree.dtw_lignesCochees | ForEach-Object { [int]"$_" })
        } catch {
            $lignesCochees = @()
        }
    }

    # Aussi prendre en compte copierPrix/copierQty depuis Firebase
    # (pour compatibilite avec l'ancien comportement sans cases a cocher)
    if ($lignesCochees.Count -gt 0) {
        # Dashboard a envoye des lignes cochees specifiques
        $articles = @($articlesTotal | Where-Object { $lignesCochees -contains [int]"$($_.sapLigne)" })
        Write-Log "INFO  Lignes filtrees selon selection ($($lignesCochees.Count) cochees -> $($articles.Count) articles)"
    } else {
        # Pas de selection specifique -> prendre seulement les ecarts
        $articles = @($articlesTotal | Where-Object { $_.statut -eq 'ECART' })
        Write-Log "INFO  Aucune selection specifique -> ecarts seulement ($($articles.Count) articles)"
    }
    # Si aucun flag copier defini, activer les deux par defaut
    if (-not $copierPrix -and -not $copierQty) {
        $copierPrix = $true
        $copierQty  = $true
    }

    Write-Log "INFO  Traitement PO $docNum (cle: $Cle) - prix=$copierPrix qty=$copierQty articles=$($articles.Count)" -Cle $Cle -BC $docNum
    if ($articles.Count -gt 0) {
        Write-Log "INFO  Premier article: sapLigne=$($articles[0].sapLigne) type=$($articles[0].sapLigne.GetType().Name)" -Cle $Cle -BC $docNum
    }

    if ($articles.Count -eq 0) {
        Write-Log "WARN  Aucun article dans l'entree Firebase - abandon." -Cle $Cle -BC $docNum
        Set-StatutDTW -Cle $Cle -Statut 'erreur' -Erreur "Aucun article dans l'entree Firebase."
        return
    }

    # ── Connexion SAP DI API ─────────────────────────────────────────────────
    $company = $null
    try {
        $company = Connect-SAP
    } catch {
        Write-Log "ERREUR Connexion SAP : $($_.Exception.Message)" -Cle $Cle -BC $docNum
        Set-StatutDTW -Cle $Cle -Statut 'erreur' -Erreur "Connexion SAP echouee : $($_.Exception.Message)"
        return
    }

    try {
        [int]$docEntry = Get-DocEntryFromDocNum -Company $company -DocNum $docNum
        Write-Log "INFO  DocEntry=$docEntry pour DocNum=$docNum" -Cle $Cle -BC $docNum

        # ── Etape 1 : Lignes PO (UnitPrice et/ou Quantity) ───────────────────
        Update-POLines -Company $company -DocEntry $docEntry -Articles $articles -CopierPrix $copierPrix -CopierQty $copierQty
        Write-Log "INFO  DI API lignes OK." -Cle $Cle -BC $docNum

        # ── Etape 2 : Price List 2 (seulement si on copie les prix) ──────────
        if ($copierPrix) {
            Update-PriceList2 -Company $company -Articles $articles
            Write-Log "INFO  DI API Price List 2 OK." -Cle $Cle -BC $docNum
        }

        # ── Etape 3 : U_NWR_ConfirmPO = Y ────────────────────────────────────
        try {
            Set-ConfirmPO -Company $company -DocEntry $docEntry
            Write-Log "INFO  DI API ConfirmPO OK." -Cle $Cle -BC $docNum
        } catch {
            Write-Log "WARN  ConfirmPO echoue : $($_.Exception.Message)" -Cle $Cle -BC $docNum
        }

        Set-StatutDTW -Cle $Cle -Statut 'ok'
        Set-CategorieOutlook -EntryID $Entree.entryID -StoreID $Entree.storeID -EstOK $true
        Write-Log "INFO  PO $docNum traite avec succes via DI API." -Cle $Cle -BC $docNum
    } catch {
        Write-Log "ERREUR DI API : $($_.Exception.Message)" -Cle $Cle -BC $docNum
        Set-StatutDTW -Cle $Cle -Statut 'erreur' -Erreur "DI API : $($_.Exception.Message)"
    } finally {
        Disconnect-SAP -Company $company
    }
}


function Set-CategorieOutlook {
    param([string]$EntryID, [string]$StoreID, [bool]$EstOK)
    if (-not $EntryID -or -not $StoreID) { return }
    $outlook = $null
    $namespace = $null
    $mail = $null
    try {
        $outlook = Get-OutlookInstance
        if (-not $outlook) { Write-Log "WARN  Outlook non disponible pour categorie"; return }
        $namespace = $outlook.GetNamespace("MAPI")
        $mail      = $namespace.GetItemFromID($EntryID, $StoreID)
        if ($null -eq $mail) { return }

        $catOK    = "Confirmation OK"
        $catEcart = "Confirmation - Ecart"
        $catNonTrouve = "Confirmation - Non trouve"
        $cats = $mail.Categories
        if ([string]::IsNullOrEmpty($cats)) { $cats = "" }
        $cats = $cats -replace [regex]::Escape($catOK), "" -replace [regex]::Escape($catEcart), "" -replace [regex]::Escape($catNonTrouve), ""
        $cats = ($cats -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }) -join ", "
        $nouvelleCat = if ($EstOK) { $catOK } else { $catEcart }
        $mail.Categories = if ($cats -ne "") { "$cats, $nouvelleCat" } else { $nouvelleCat }
        $mail.Save()
        Write-Log "INFO  Categorie Outlook mise a jour : $nouvelleCat"
    } catch {
        Write-Log "WARN  Impossible de mettre a jour la categorie Outlook : $($_.Exception.Message)"
    } finally {
        if ($mail) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) | Out-Null } catch {} }
        if ($namespace) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace) | Out-Null } catch {} }
    }
}

function Set-StatutConfirmation {
    param([string]$Cle, [string]$Statut, [string]$Erreur = $null)
    $body = @{ envoyer_confirmation = $Statut; envoyer_confirmation_le = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss"); actionRequise = $false }
    if ($Erreur) { $body["envoyer_confirmation_erreur"] = $Erreur }
    try {
        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$Cle.json" `
            -Method Patch `
            -Body ($body | ConvertTo-Json -Compress) `
            -ContentType "application/json" `
            -TimeoutSec 15
    } catch {
        Write-Log "WARN  Impossible de mettre a jour statut confirmation pour '$Cle' : $($_.Exception.Message)"
    }
}

function Convert-HtmlVersPDF {
    <#
    Convertit un fichier HTML en PDF via Microsoft Edge en mode headless
    (deja installe sur toute machine Windows 10/11 -- aucune dependance
    externe comme iTextSharp/wkhtmltopdf). Ne prend jamais le controle du
    clavier/souris de l'utilisateur (contrairement a l'ancienne methode
    SendKeys), tourne entierement en arriere-plan.
    #>
    param([string]$CheminHtml, [string]$CheminPdfDest)

    $edgeCandidates = @(
        "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
        "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
    )
    $edge = $edgeCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $edge) { throw "Microsoft Edge introuvable pour la conversion HTML vers PDF." }

    if (Test-Path $CheminPdfDest) { Remove-Item $CheminPdfDest -Force -ErrorAction SilentlyContinue }

    $uriFichier = "file:///" + ($CheminHtml -replace '\\', '/')
    $argsList = @(
        "--headless",
        "--disable-gpu",
        "--no-sandbox",
        "--print-to-pdf=`"$CheminPdfDest`"",
        "--no-pdf-header-footer",
        "`"$uriFichier`""
    )
    # Attente bornee : -Wait pouvait bloquer la boucle principale indefiniment
    # si Edge restait accroche (mise a jour, profil verrouille, etc.)
    $proc = Start-Process -FilePath $edge -ArgumentList $argsList -PassThru -WindowStyle Hidden
    if (-not $proc.WaitForExit(90000)) {
        try { $proc.Kill() } catch {}
        Write-Log "WARN  Edge headless bloque plus de 90 s -- processus tue."
    }

    # Edge headless peut prendre un instant a finir d'ecrire le fichier
    $attente = 0
    while (-not (Test-Path $CheminPdfDest) -and $attente -lt 10) { Start-Sleep -Milliseconds 500; $attente++ }

    if (-not (Test-Path $CheminPdfDest)) {
        $code = ""; try { $code = $proc.ExitCode } catch {}
        throw "Echec de la generation PDF (code de sortie Edge: $code)."
    }
}

function New-HtmlBonCommandeRevise {
    <#
    Construit le HTML du bon de commande revise a partir des donnees deja
    en main dans Firebase (entete + articles captures lors de la comparaison
    initiale) -- ne touche jamais a SAP ni au PDF original. Reproduit la
    mise en page du vrai gabarit Gromec (logo, disposition), avec un bandeau
    "revise" et les lignes modifiees surlignees en jaune.
    #>
    param([object]$Entree, [string]$CheminSortie)

    $entete = $Entree.entete
    if ($null -eq $entete) { $entete = @{ } }

    $logoBase64 = ""
    if (Test-Path $Logo_Gromec) {
        try { $logoBase64 = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($Logo_Gromec)) } catch {}
    }

    $devise = if ($Entree.devise) { $Entree.devise } else { "CAD" }

    $lignesHtml = ""
    $i = 0
    $sousTotal = 0.0
    $articlesTries = @($Entree.articles | Sort-Object { [int]$_.sapLigne })
    foreach ($a in $articlesTries) {
        $i++
        $prixSap = [double]$a.sapPrix
        $prixConfirme = if ($a.pdfPrix -and [double]$a.pdfPrix -gt 0) { [double]$a.pdfPrix } else { $prixSap }
        $qteSap = [double]$a.sapQty
        $qteConfirmee = if ($a.pdfQty -and [double]$a.pdfQty -gt 0) { [double]$a.pdfQty } else { $qteSap }
        $total = [math]::Round($prixConfirme * $qteConfirmee, 2)
        $sousTotal += $total

        $modifie = ([math]::Abs($prixConfirme - $prixSap) -gt 0.001) -or ([math]::Abs($qteConfirmee - $qteSap) -gt 0.0001)
        $classe = if ($modifie) { "alt modifie" } elseif ($i % 2 -eq 0) { "alt" } else { "" }

        $articleAffiche = $a.sapArticle -replace '^0+(?=.)', ''
        $lignesHtml += "<tr class=`"$classe`"><td>$i</td><td>$articleAffiche</td><td>$($a.sapCode)</td><td>$($a.sapDesc)</td><td class=`"num`">$("{0:N2}" -f $qteConfirmee)</td><td class=`"num`">$("{0:N2}" -f $prixConfirme)&nbsp;`$</td><td class=`"num`">$("{0:N2}" -f $total)&nbsp;`$</td></tr>`n"
    }

    $tps = [math]::Round($sousTotal * $Script:ParamTPS, 2)
    $tvq = [math]::Round($sousTotal * $Script:ParamTVQ, 2)
    $totalFinal = [math]::Round($sousTotal + $tps + $tvq, 2)
    $attention = if ($entete.fournisseurAttention) { "À L'ATTENTION DE: $($entete.fournisseurAttention)" } else { "" }

    $html = @"
<!doctype html>
<html><head><meta charset="utf-8"><style>
  @page { size: 612px 792px; margin: 0; }
  body { font-family: Arial, Helvetica, sans-serif; font-size: 11px; color: #222; margin: 0; padding: 36px 42px; width: 528px; }
  .top { display: flex; justify-content: space-between; align-items: flex-start; }
  .logo { height: 46px; }
  .titre { font-size: 26px; color: #444; font-weight: normal; text-align: right; }
  .infobox { text-align: right; font-size: 11px; margin-top: 6px; }
  .infobox table { margin-left: auto; border-collapse: collapse; }
  .infobox td { padding: 1px 0; }
  .infobox td.lbl { font-weight: bold; padding-right: 10px; }
  .infobox td.val.bc { font-size: 15px; font-weight: bold; }
  .adr { font-size: 11px; margin-top: 6px; line-height: 1.4; }
  .cols { display: flex; justify-content: space-between; margin-top: 18px; }
  .col { width: 48%; }
  .col-hd { display:flex; justify-content: space-between; border-bottom: 1px solid #333; padding-bottom: 3px; margin-bottom: 6px; font-weight: bold; }
  table.items { width: 100%; border-collapse: collapse; margin-top: 22px; font-size: 10.5px; }
  table.items th { text-align: left; border-bottom: 1px solid #333; padding: 6px 4px; font-size: 10.5px; }
  table.items th.num { text-align: right; }
  table.items td { padding: 8px 4px; vertical-align: top; }
  table.items td.num { text-align: right; white-space: nowrap; }
  table.items tr.alt { background: #f0f0f0; }
  .modifie { background: #fff3b0 !important; font-weight: bold; }
  .totaux { margin-top: 26px; display:flex; justify-content: flex-end; }
  .totaux table { border-collapse: collapse; font-size: 11px; }
  .totaux td { padding: 2px 6px; text-align: right; }
  .totaux tr.total td { font-weight: bold; border-top: 1px solid #333; padding-top: 4px; }
  .bandeau-revise { background:#fdecea; border:1px solid #e57373; color:#b23b3b; font-weight:bold; padding:8px 12px; margin-bottom:16px; font-size:12px; text-align:center; border-radius:4px; }
  .note { margin-top: 40px; display:flex; gap: 16px; border-top: 1px solid #999; padding-top: 8px; }
  .signature { font-size: 10px; text-align:center; width: 140px; }
  .signature img { max-height: 40px; }
  .note-txt { font-size: 9.5px; text-align: justify; flex:1; }
  .footer { margin-top: 20px; font-size: 10px; display:flex; justify-content: space-between; }
</style></head>
<body>
  <div class="bandeau-revise">BON DE COMMANDE RÉVISÉ — prix mis à jour suite à confirmation fournisseur</div>
  <div class="top">
    <img class="logo" src="data:image/png;base64,$logoBase64">
    <div class="titre">Bon de commande</div>
  </div>
  <div class="top" style="margin-top:4px;">
    <div class="adr">
      $($Script:ParamAdresse1)<br>$($Script:ParamAdresse2)<br>Tél: 418-549-5961<br>Email: gromec@gromec.com
    </div>
    <div class="infobox">
      <table>
        <tr><td class="lbl">No. bon de commande:</td><td class="val bc">$($Entree.numeroCommande)</td></tr>
        <tr><td class="lbl">Date du document:</td><td class="val">$($entete.dateDocument)</td></tr>
        <tr><td class="lbl">Conditions de paiement:</td><td class="val">$($entete.conditionsPaiement)</td></tr>
        <tr><td class="lbl">Date de livraison:</td><td class="val">$($entete.dateLivraison)</td></tr>
        <tr><td class="lbl">Acheteur:</td><td class="val">$($Script:ParamNomAcheteur)</td></tr>
        <tr><td class="lbl">No Compte :</td><td class="val">$($entete.noCompteAchete)</td></tr>
      </table>
    </div>
  </div>
  <div class="cols">
    <div class="col">
      <div class="col-hd"><span>Acheté à :</span><span>$($entete.noCompteAchete)</span></div>
      $($entete.fournisseurNom)<br>
      $($entete.fournisseurAdresse1)<br>
      $($entete.fournisseurAdresse2)<br>
      $($entete.fournisseurPays)<br>
      TÉL.: $($entete.fournisseurTel)<br>
      $attention
    </div>
    <div class="col">
      <div class="col-hd"><span>Expédié à :</span></div>
      $($Script:ParamAdresse1)<br>$($Script:ParamAdresse2)<br>CANADA
    </div>
  </div>
  <table class="items">
    <thead><tr><th>#</th><th># Produit</th><th># Code manuf.</th><th>Description.</th><th class="num">Qté</th><th class="num">Prix</th><th class="num">Total</th></tr></thead>
    <tbody>
      $lignesHtml
    </tbody>
  </table>
  <div class="totaux">
    <table>
      <tr><td>Sous-Total</td><td>$("{0:N2}" -f $sousTotal) `$</td></tr>
      <tr><td>TPS $("{0:N3}" -f ($Script:ParamTPS * 100))</td><td>$("{0:N2}" -f $tps) `$</td></tr>
      <tr><td>TVQ $("{0:N3}" -f ($Script:ParamTVQ * 100))</td><td>$("{0:N2}" -f $tvq) `$</td></tr>
      <tr class="total"><td>Total $devise</td><td>$("{0:N2}" -f $totalFinal) `$</td></tr>
    </table>
  </div>
  <div class="note">
    <div class="signature">
      <div style="height:34px;"></div>
      <div style="border-top:1px solid #333; padding-top:2px;">Signataire autorisé</div>
    </div>
    <div class="note-txt">
      NOTE AU FOURNISSEUR: S.V.P. NOUS CONFIRMER LES PRIX ET DÉLAIS DE LIVRAISON POUR CHAQUE LIGNE DE COMMANDE AU: $($Script:ParamCourrielContact). TOUTE MODIFICATION DE PRIX DEVRA ÊTRE COMMUNIQUÉE DANS LES 24 HEURES. SANS QUOI LE PAIEMENT SERA FAIT SELON LES PRIX DE NOTRE COMMANDE.
    </div>
  </div>
  <div class="footer"><span>USAGER: $($Script:ParamNomAcheteur)</span><span>Page: 1 de 1</span></div>
</body></html>
"@

    [System.IO.File]::WriteAllText($CheminSortie, $html, [System.Text.Encoding]::UTF8)
}

function New-BrouillonOutlook {
    param([object]$Entree, [string]$CheminPDF)

    $entryID = $Entree.entryID
    $storeID = $Entree.storeID
    $bc      = $Entree.numeroCommande

    $outlook = $null; $namespace = $null; $mailOrig = $null; $brouillon = $null
    try {
        $outlook = Get-OutlookInstance
        if (-not $outlook) { throw "Outlook non disponible" }
        $namespace = $outlook.GetNamespace("MAPI")
        $mailOrig  = $namespace.GetItemFromID($entryID, $storeID)

        $brouillon = $mailOrig.ReplyAll()
        $brouillon.Subject  = "Bon de commande revise -- BC $bc"
        $brouillon.HTMLBody = "<html><body><p>Bonjour,</p><p>Veuillez trouver ci-joint notre bon de commande revise (BC $bc).</p><p>Merci, bonne journee</p></body></html>"
        if ($CheminPDF -and (Test-Path $CheminPDF)) {
            $null = $brouillon.Attachments.Add($CheminPDF)
        }
        $brouillon.Save()

        Write-Log "INFO  Brouillon cree dans Outlook pour BC $bc."
    } catch {
        throw "Erreur creation brouillon Outlook : $($_.Exception.Message)"
    } finally {
        if ($brouillon)  { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($brouillon)  | Out-Null } catch {} }
        if ($mailOrig)   { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mailOrig)   | Out-Null } catch {} }
        if ($namespace)  { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace)  | Out-Null } catch {} }
    }
}

function Invoke-EnvoyerConfirmationFournisseur {
    param([string]$Cle, [object]$Entree)

    $bc = $Entree.numeroCommande
    Write-Log "INFO  Confirmation fournisseur BC $bc (cle: $Cle)." -Cle $Cle -BC $bc

    $cheminHtml = Join-Path $Temp_Dossier "bc_revise_$bc.html"
    $cheminPdf  = Join-Path $Temp_Dossier "bc_revise_$bc.pdf"

    try {
        if (-not (Test-Path $Temp_Dossier)) { New-Item -ItemType Directory -Path $Temp_Dossier -Force | Out-Null }

        # Genere le PDF revise nous-memes a partir des donnees deja en main
        # (entete + articles captures lors de la comparaison) -- aucune
        # interaction avec SAP, aucun SendKeys, ne bloque jamais le poste.
        New-HtmlBonCommandeRevise -Entree $Entree -CheminSortie $cheminHtml
        Convert-HtmlVersPDF -CheminHtml $cheminHtml -CheminPdfDest $cheminPdf
        Write-Log "INFO  PDF revise genere pour BC $bc."

        New-BrouillonOutlook -Entree $Entree -CheminPDF $cheminPdf

        Set-StatutConfirmation -Cle $Cle -Statut 'envoye'
        Write-Log "INFO  BC $bc -- confirmation fournisseur preparee avec succes."

    } catch {
        Write-Log "ERREUR confirmation fournisseur BC $bc : $($_.Exception.Message)"
        Set-StatutConfirmation -Cle $Cle -Statut 'erreur' -Erreur $_.Exception.Message
    } finally {
        Remove-Item $cheminHtml -Force -ErrorAction SilentlyContinue
        Remove-Item $cheminPdf -Force -ErrorAction SilentlyContinue
    }
}



function Set-ReponseFournisseur {
    param([string]$Adresse, [bool]$EstConfirmation)
    $fichier = "U:\GromecOutlook\fournisseurs_appris.csv"
    $nbOui = 0; $nbNon = 0
    $lignes = @(); $trouve = $false

    if (Test-Path $fichier) {
        foreach ($ligne in Get-Content $fichier) {
            $champs = $ligne -split ","
            if ($champs.Count -ge 3 -and $champs[0].Trim().ToLower() -eq $Adresse.ToLower()) {
                $nbOui = [int]$champs[1]; $nbNon = [int]$champs[2]
                if ($EstConfirmation) { $nbOui++ } else { $nbNon++ }
                $lignes += "$Adresse,$nbOui,$nbNon"
                $trouve = $true
            } else {
                $lignes += $ligne
            }
        }
    }
    if (-not $trouve) {
        if ($EstConfirmation) { $lignes += "$Adresse,1,0" } else { $lignes += "$Adresse,0,1" }
    }
    $lignes | Out-File -FilePath $fichier -Encoding ASCII -Force
    Write-Log "INFO  fournisseurs_appris.csv mis a jour : $Adresse -> $(if ($EstConfirmation) { 'OUI' } else { 'NON' })"
}

function Set-ReponseCorps {
    param([string]$Adresse, [bool]$VerifierCorps)
    $fichier = "U:\GromecOutlook\comportement_corps.csv"
    $nbCorps = 0; $nbPdf = 0
    $lignes = @(); $trouve = $false

    if (Test-Path $fichier) {
        foreach ($ligne in Get-Content $fichier) {
            $champs = $ligne -split ","
            if ($champs.Count -ge 3 -and $champs[0].Trim().ToLower() -eq $Adresse.ToLower()) {
                $nbCorps = [int]$champs[1]; $nbPdf = [int]$champs[2]
                if ($VerifierCorps) { $nbCorps++; $nbPdf = 0 } else { $nbPdf++; $nbCorps = 0 }
                $lignes += "$Adresse,$nbCorps,$nbPdf"
                $trouve = $true
            } else {
                $lignes += $ligne
            }
        }
    }
    if (-not $trouve) {
        if ($VerifierCorps) { $lignes += "$Adresse,1,0" } else { $lignes += "$Adresse,0,1" }
    }
    $lignes | Out-File -FilePath $fichier -Encoding ASCII -Force
    Write-Log "INFO  comportement_corps.csv mis a jour : $Adresse -> $(if ($VerifierCorps) { 'CORPS' } else { 'PDF' })"
}

function Invoke-TraiterReclassification {
    param([object]$Reclassif, [string]$CleFirebase)

    $expediteur      = $Reclassif.expediteur
    $estConfirmation = [bool]$Reclassif.estConfirmation
    $classification  = $Reclassif.classification
    $sujet           = $Reclassif.sujet

    Write-Log "INFO  Reclassification manuelle : $expediteur -> $classification"

    try {
        # Supprimer la reclassification de Firebase EN PREMIER pour eviter une boucle
        # infinie si VerifierConfirmation.ps1 crashe avant la fin du traitement.
        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/reclassifications/$CleFirebase.json" `
            -Method Delete -TimeoutSec 15
        Write-Log "INFO  Reclassification '$CleFirebase' supprimee de Firebase (pre-traitement)."

        # Mettre a jour fournisseurs_appris.csv
        Set-ReponseFournisseur -Adresse $expediteur -EstConfirmation $estConfirmation

        # Si c est une confirmation, relancer VerifierConfirmation.ps1 avec -Force
        if ($estConfirmation) {
            $entryID = $Reclassif.entryID
            $storeID = $Reclassif.storeID
            $ps1Path = "U:\GromecOutlook\VerifierConfirmation.ps1"

            Write-Log "INFO  Retraitement force : lancement de VerifierConfirmation.ps1 pour $sujet"
            $proc = Start-Process -FilePath "powershell.exe" `
                -ArgumentList "-ExecutionPolicy Bypass -File `"$ps1Path`" -EntryID `"$entryID`" -StoreID `"$storeID`" -Force" `
                -WindowStyle Hidden `
                -PassThru
            if (-not $proc.WaitForExit(300000)) {
                Write-Log "WARN  Retraitement timeout (5 min) pour : $sujet -- processus tue."
                try { $proc.Kill() } catch {}
            } else {
                Write-Log "INFO  Retraitement termine pour : $sujet"
            }
        }

        # Enregistrer comme correction pour le few-shot learning
        $correction = @{
            type = if ($estConfirmation) { "faux_ecart" } else { "faux_ok" }
            raison = "Reclassification manuelle Outlook : $classification"
            date = (Get-Date -Format "yyyy-MM-ddTHH:mm:ss")
            fournisseur = $expediteur
            sujet = ($sujet -replace '"','\"').Substring(0, [Math]::Min(100, $sujet.Length))
            source = "outlook_reclassification"
        }
        try {
            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/corrections.json" `
                -Method Post `
                -Body ($correction | ConvertTo-Json -Compress) `
                -ContentType "application/json" `
                -TimeoutSec 10
            Write-Log "INFO  Correction enregistree pour apprentissage : $expediteur -> $classification"
        } catch {
            Write-Log "WARN  Impossible d'enregistrer la correction : $($_.Exception.Message)"
        }

        Write-Log "INFO  Reclassification '$CleFirebase' traitee avec succes."

    } catch {
        Write-Log "ERREUR reclassification '$CleFirebase' : $($_.Exception.Message)"
        try { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/reclassifications/$CleFirebase.json" -Method Delete -TimeoutSec 10 | Out-Null } catch {}
    }
}


# ── Boucle principale ─────────────────────────────────────────────────────────
# Synchroniser domaines_exclus depuis Firebase au demarrage
try {
    $domainesFirebase = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/domaines_exclus.json" -Method Get -TimeoutSec 10
    if ($null -ne $domainesFirebase -and $domainesFirebase -ne "null") {
        $fichierExclus = "U:\GromecOutlook\domaines_exclus.csv"
        $domaines = @()
        $domainesFirebase.PSObject.Properties | ForEach-Object { $domaines += $_.Value }
        $domaines | Where-Object { $_ -ne "" } | Sort-Object -Unique | Set-Content -Path $fichierExclus -Encoding UTF8
        Write-Log "INFO  domaines_exclus.csv synchronise ($($domaines.Count) domaine(s))."
    }
} catch {
    Write-Log "WARN  Impossible de synchroniser domaines_exclus : $($_.Exception.Message)"
}

# ── Verrou d'instance unique ────────────────────────────────────────────────
# Empeche deux copies de SyncDTW.ps1 de tourner en parallele (ex: apres un
# crash + redemarrage manuel sans fermer l'ancienne instance), ce qui pourrait
# dupliquer un import DI API pour le meme PO. Le mutex est relache automatiquement
# par Windows si le processus se termine, meme anormalement.
$FichierPidSync = Join-Path (Split-Path $PSCommandPath) "SyncDTW.pid"
$Script:MutexInstance = New-Object System.Threading.Mutex($false, "Global\GromecSyncDTW_InstanceUnique")
$Script:MutexAcquis = $false
try {
    $Script:MutexAcquis = $Script:MutexInstance.WaitOne(0)
} catch [System.Threading.AbandonedMutexException] {
    # L'instance precedente a ete tuee sans liberer le verrou : on en herite
    $Script:MutexAcquis = $true
    Write-Log "INFO  Verrou d'une instance precedente terminee anormalement recupere."
}
if (-not $Script:MutexAcquis) {
    $pidAutre = ""
    try { if (Test-Path $FichierPidSync) { $pidAutre = (Get-Content $FichierPidSync -Raw).Trim() } } catch {}
    $infoPid = if ($pidAutre) { " (PID $pidAutre -- Stop-Process -Id $pidAutre pour l'arreter)" } else { "" }
    Write-Log "AVERT une autre instance de SyncDTW.ps1 tourne deja$infoPid - arret de cette copie."
    exit 0
}
try { Set-Content -Path $FichierPidSync -Value $PID -Encoding ASCII } catch {}

Write-Log "INFO  SyncDTW.ps1 demarre. Poll toutes les ${IntervalleSecondes}s."

# Migration unique: initialiser actionRequise sur les entrees existantes.
# Vraiment "unique" : gatee par un drapeau persiste dans Firebase, sinon ce
# bloc retelechargeait TOUT l'historique (potentiellement plusieurs Mo) a
# CHAQUE demarrage du script -- couteux en bande passante Firebase si le
# script redemarre souvent (auto-update, crash-loop avant le fix de la
# boucle principale, tache planifiee, etc.).
try {
    $dejaFaite = $null
    try {
        $dejaFaite = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/parametres/migration_actionRequise_faite.json" -Method Get -TimeoutSec 10
    } catch {}

    if ($dejaFaite -ne $true) {
        $histMigration = Get-Historique
        if ($null -ne $histMigration) {
            $nbMigre = 0
            foreach ($cle in $histMigration.PSObject.Properties.Name) {
                $e = $histMigration.$cle
                if ($null -eq $e.actionRequise) {
                    $besoinAction = ($e.dtw_copierPrix -eq $true) -or ($e.dtw_copierQty -eq $true) -or
                                    ($e.dtw_statut -eq 'en_attente') -or ($e.aReessayer -eq $true) -or
                                    ($e.envoyer_confirmation -eq 'en_attente') -or
                                    (($e.statut -eq 'OK' -or ($e.statut -eq 'ECART' -and $e.resolu -eq $true)) -and $e.syncSAP -ne $true)
                    try {
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$cle.json" `
                            -Method Patch -Body (@{ actionRequise = [bool]$besoinAction } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                        $nbMigre++
                    } catch {}
                }
            }
            if ($nbMigre -gt 0) { Write-Log "INFO  Migration actionRequise : $nbMigre entree(s) mises a jour." }
        }
        try {
            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/parametres/migration_actionRequise_faite.json" `
                -Method Put -Body 'true' -ContentType "application/json" -TimeoutSec 10
        } catch {}
    }
} catch {
    Write-Log "WARN  Erreur migration actionRequise : $($_.Exception.Message)"
}

$Script:DernierCheckQueues = [datetime]::MinValue
$Script:DernierScanInbox = [datetime]::MinValue

$DerniereePurgeLogs = Get-Date "2000-01-01"

# ── Connexion Outlook pour l'envoi automatique des relances (optionnel) ────
# Seulement si active dans les parametres -- sinon aucune dependance a
# Outlook n'est ajoutee au demarrage de SyncDTW.ps1.
$Script:OutlookRelance = $null
if ($Script:ParamActiverEnvoiRelance) {
    try {
        $Script:OutlookRelance = New-Object -ComObject Outlook.Application
        Write-Log "INFO  Connexion Outlook etablie -- envoi automatique des relances actif."
    } catch {
        Write-Log "ERREUR Connexion Outlook impossible pour l'envoi des relances : $($_.Exception.Message)"
    }
}

$Script:CourrielsDejaVus = [System.Collections.Generic.HashSet[string]]::new()
$Script:ConversationsTraitees = [System.Collections.Generic.HashSet[string]]::new()
$Script:DernierChargementConvTraitees = [datetime]::MinValue
$Script:ProcessVC = $null
$Script:HeureDemarrageSyncDTW = Get-Date
# Rattrapage : courriels deja tentes pendant le lot en cours. Evite de
# boucler indefiniment sur un courriel qui echoue sans etre marque.
$Script:RattrapageDejaTentes = [System.Collections.Generic.HashSet[string]]::new()
$Script:OutlookGeneral = $null
$FichierConvTraitees = Join-Path (Split-Path $PSCommandPath) "conversations_traitees.csv"

function Get-OutlookInstance {
    if ($Script:OutlookRelance) { return $Script:OutlookRelance }
    if ($null -ne $Script:OutlookGeneral) {
        try { $null = $Script:OutlookGeneral.Name; return $Script:OutlookGeneral } catch {}
        $Script:OutlookGeneral = $null
    }
    try {
        $Script:OutlookGeneral = New-Object -ComObject Outlook.Application
        return $Script:OutlookGeneral
    } catch { return $null }
}

# ── Notes de livraison (U_GRO_NoteLiv) ─────────────────────────────────────
# Detecte des mots-cles (transporteurs) dans le corps des bons de commande
# envoyes aux fournisseurs, et les ecrit dans le champ U_GRO_NoteLiv de
# l'en-tete du PO dans SAP. La liste de mots-cles est modifiable depuis le
# dashboard (Firebase : gromec_vba/parametres/mots_cles_livraison).
$Script:MotsClesLivraison    = @()
$Script:DernierCheckNoteLiv  = [datetime]::MinValue
$Script:NoteLivTraitees      = [System.Collections.Generic.HashSet[string]]::new()
$Script:NoteLivChargee       = $false
$Script:JoursNoteLiv         = 7
$FichierNoteLivTraitees      = Join-Path (Split-Path $PSCommandPath) "notes_livraison_traitees.txt"

function Sync-MotsClesLivraison {
    try {
        $rep = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/parametres/mots_cles_livraison.json" -Method Get -TimeoutSec 5
        $liste = @()
        if ($null -ne $rep -and $rep -ne "null") {
            foreach ($prop in $rep.PSObject.Properties) {
                $val = $prop.Value
                if ($val -is [PSCustomObject] -and $val.mot) { $liste += [string]$val.mot }
                elseif ($val -is [string]) { $liste += $val }
            }
        }
        $Script:MotsClesLivraison = @($liste | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ -ne '' })
    } catch {}
}

# Minuscules + accents retires, pour comparer "Delivro", "DELIVRO" et "delivro".
function ConvertTo-TexteNormalise {
    param([string]$Texte)
    if ([string]::IsNullOrEmpty($Texte)) { return '' }
    $sb = New-Object System.Text.StringBuilder
    foreach ($c in $Texte.Normalize([System.Text.NormalizationForm]::FormD).ToCharArray()) {
        if ([System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($c)
        }
    }
    return $sb.ToString().ToLowerInvariant()
}

function Import-NoteLivTraitees {
    if ($Script:NoteLivChargee) { return }
    $Script:NoteLivChargee = $true
    try {
        if (Test-Path $FichierNoteLivTraitees) {
            foreach ($l in [System.IO.File]::ReadAllLines($FichierNoteLivTraitees)) {
                $t = $l.Trim()
                if ($t -ne '') { $null = $Script:NoteLivTraitees.Add($t) }
            }
        }
    } catch {}
}

function Add-NoteLivTraitee {
    param([string]$DocNum)
    if (-not $Script:NoteLivTraitees.Add($DocNum)) { return }
    try { [System.IO.File]::AppendAllText($FichierNoteLivTraitees, "$DocNum`r`n") } catch {}
}

# Parcourt les Elements envoyes et retourne les BC dont le corps contient au
# moins un mot-cle. Ne retient que le PREMIER courriel d'une chaine : le sujet
# doit commencer par "Commande fournisseur -" ou "Purchase order -", donc sans
# prefixe RE: / TR: / FW:.
function Get-BonsCommandeEnvoyesAvecMotsCles {
    param([object]$Outlook, [int]$Jours = 7)
    $resultats = @()
    if (-not $Outlook) { return $resultats }
    if ($Script:MotsClesLivraison.Count -eq 0) { return $resultats }

    $ns = $null; $sent = $null
    try {
        $ns   = $Outlook.GetNamespace("MAPI")
        $sent = $ns.GetDefaultFolder(5)   # olFolderSentMail
        $filtre = (Get-Date).AddDays(-$Jours).ToString("MM/dd/yyyy")
        $items = $sent.Items
        $items.Sort("[SentOn]", $true)
        $items = $items.Restrict("[SentOn] >= '$filtre'")

        $rxSujet  = [regex]'^\s*(?:commande fournisseur|purchase order)\s*[-–—]'
        $rxDocNum = [regex]'\b9\d{6}\b'   # DocNum SAP : 9 suivi de 6 chiffres (ex. 9006060)

        $item = $items.GetFirst()
        while ($null -ne $item) {
            try {
                if ($item.Class -eq 43) {
                    $sujet = ''
                    try { $sujet = [string]$item.Subject } catch {}
                    if ($rxSujet.IsMatch((ConvertTo-TexteNormalise $sujet))) {
                        $m = $rxDocNum.Match($sujet)
                        if ($m.Success -and -not $Script:NoteLivTraitees.Contains($m.Value)) {
                            $docNum = $m.Value
                            $corps = ''
                            try { $corps = [string]$item.Body } catch {}
                            $corpsNorm = ConvertTo-TexteNormalise $corps
                            $trouves = @()
                            foreach ($mot in $Script:MotsClesLivraison) {
                                $motNorm = ConvertTo-TexteNormalise $mot
                                if ($motNorm -eq '') { continue }
                                $rxMot = [regex]('(?<![\p{L}\d])' + [regex]::Escape($motNorm) + '(?![\p{L}\d])')
                                if ($rxMot.IsMatch($corpsNorm) -and ($trouves -notcontains $mot)) { $trouves += $mot }
                            }
                            if ($trouves.Count -gt 0) {
                                $resultats += @{ DocNum = $docNum; Note = ($trouves -join ', ') }
                            } else {
                                # Aucun mot-cle : rien a ecrire, on ne rescanne plus ce BC.
                                Add-NoteLivTraitee $docNum
                            }
                        }
                    }
                }
            } catch {
                # courriel illisible -- on passe au suivant
            }
            $item = $items.GetNext()
        }
    } catch {
        Write-Log "WARN  Erreur scan des envoyes pour NoteLiv : $($_.Exception.Message)"
    } finally {
        Clear-ComObjet $sent
        Clear-ComObjet $ns
    }
    return $resultats
}

# Ecrit la note dans U_GRO_NoteLiv (en-tete du PO). N'ecrase jamais une
# valeur existante. Retourne $true si une ecriture a eu lieu.
function Set-NoteLivraison {
    param($Company, [string]$DocNum, [string]$Note)
    [int]$docEntry = Get-DocEntryFromDocNum -Company $Company -DocNum $DocNum
    $oPO = $Company.GetBusinessObject($BO_PurchaseOrders)
    try {
        if (-not $oPO.GetByKey($docEntry)) {
            throw "Impossible de charger PO DocEntry $docEntry : $($Company.GetLastErrorDescription())"
        }
        $champ = $oPO.UserFields.Fields.Item("U_GRO_NoteLiv")
        $actuel = ''
        try { $actuel = [string]$champ.Value } catch {}
        if ($actuel.Trim() -ne '') {
            Write-Log "INFO  NoteLiv deja remplie pour PO $DocNum ('$actuel') -- laissee telle quelle" -BC $DocNum
            return $false
        }
        $champ.Value = $Note
        $ret = $oPO.Update()
        if ($ret -ne 0) { throw "Erreur Update NoteLiv : $($Company.GetLastErrorDescription())" }
        Write-Log "INFO  NoteLiv ecrite pour PO $DocNum : $Note" -BC $DocNum
        return $true
    } finally {
        Clear-ComObjet $oPO
    }
}


function Sync-ConversationsTraitees {
    if (((Get-Date) - $Script:DernierChargementConvTraitees).TotalSeconds -lt 60) { return }
    try {
        if (Test-Path $FichierConvTraitees) {
            $lignes = [System.IO.File]::ReadAllLines($FichierConvTraitees)
            foreach ($l in $lignes) { $null = $Script:ConversationsTraitees.Add($l.Trim()) }
        }
    } catch {}
    $Script:DernierChargementConvTraitees = Get-Date
}

function Invoke-ScanCourrielsManques {
    param($Outlook)
    $ns = $null; $inbox = $null; $items = $null
    try {
        if ($null -ne $Script:ProcessVC -and -not $Script:ProcessVC.HasExited) { return }

        Sync-ConversationsTraitees

        $ns = $Outlook.GetNamespace("MAPI")
        $inbox = $ns.GetDefaultFolder(6)  # olFolderInbox
        $items = $inbox.Items
        $items.Sort("[ReceivedTime]", $true)

        $heuresDepuisDemarrage = ((Get-Date) - $Script:HeureDemarrageSyncDTW).TotalHours
        if ($heuresDepuisDemarrage -lt 0.1) {
            $heuresScan = 72
        } else {
            $heuresScan = [Math]::Max(2, [Math]::Min($heuresDepuisDemarrage + 1, 16))
        }
        $limite = (Get-Date).AddHours(-$heuresScan)
        $scriptPath = Join-Path (Split-Path $PSCommandPath) "VerifierConfirmation.ps1"

        for ($idx = 1; $idx -le $items.Count; $idx++) {
            $item = $null
            try {
                $item = $items.Item($idx)
                if ($item.Class -ne 43) { continue }
                if ($item.ReceivedTime -lt $limite) { break }

                $eid = $item.EntryID
                if ($Script:CourrielsDejaVus.Contains($eid)) { continue }

                $cats = $item.Categories
                if ($cats -like "*Confirmation OK*" -or $cats -like "*Confirmation - Ecart*" -or
                    $cats -like "*Non-confirmation*" -or $cats -like "*Exclu*") {
                    $null = $Script:CourrielsDejaVus.Add($eid)
                    continue
                }

                if (-not $item.UnRead) {
                    $null = $Script:CourrielsDejaVus.Add($eid)
                    continue
                }

                $convID = $item.ConversationID
                if ($Script:ConversationsTraitees.Contains($convID)) {
                    $null = $Script:CourrielsDejaVus.Add($eid)
                    continue
                }

                if ($item.Attachments.Count -eq 0 -and
                    $item.Subject -notmatch '(?i)(confirmation|order.?ack|sales.?order|accus.+r.+ception)') {
                    $null = $Script:CourrielsDejaVus.Add($eid)
                    continue
                }

                $null = $Script:CourrielsDejaVus.Add($eid)
                $sid = $item.Parent.StoreID
                Write-Log "INFO  Scan inbox : courriel non traite detecte -- $($item.Subject)"
                try {
                    $Script:ProcessVC = Start-Process powershell -ArgumentList "-ExecutionPolicy Bypass -WindowStyle Hidden -File `"$scriptPath`" -EntryID `"$eid`" -StoreID `"$sid`"" -WindowStyle Hidden -PassThru
                    return
                } catch {
                    Write-Log "WARN  Scan inbox : impossible de lancer VerifierConfirmation pour $($item.Subject) : $($_.Exception.Message)"
                }
            } finally {
                if ($item) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($item) | Out-Null } catch {} }
            }
        }

        if ($Script:CourrielsDejaVus.Count -gt 1000) { $Script:CourrielsDejaVus.Clear() }
    } catch {
        Write-Log "WARN  Erreur scan inbox : $($_.Exception.Message)"
    } finally {
        if ($items) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($items) | Out-Null } catch {} }
        if ($inbox) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($inbox) | Out-Null } catch {} }
        if ($ns)    { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ns) | Out-Null } catch {} }
    }
}

function Get-CourrielsRattrapage {
    # Retourne les courriels non traites entre deux dates, du plus ancien au
    # plus recent. Memes filtres que Invoke-ScanCourrielsManques, mais sans
    # le plafond de 72h : c'est l'utilisateur qui choisit la plage.
    param($Outlook, [datetime]$DateDebut, [datetime]$DateFin)
    $resultats = @()
    $ns = $null; $inbox = $null; $items = $null
    try {
        $ns = $Outlook.GetNamespace("MAPI")
        $inbox = $ns.GetDefaultFolder(6)  # olFolderInbox
        $items = $inbox.Items
        $items.Sort("[ReceivedTime]", $false)   # du plus ancien au plus recent
        for ($idx = 1; $idx -le $items.Count; $idx++) {
            $item = $null
            try {
                $item = $items.Item($idx)
                if ($item.Class -ne 43) { continue }
                if ($item.ReceivedTime -lt $DateDebut) { continue }
                if ($item.ReceivedTime -gt $DateFin) { break }

                $cats = $item.Categories
                if ($cats -like "*Confirmation OK*" -or $cats -like "*Confirmation - Ecart*" -or
                    $cats -like "*Non-confirmation*" -or $cats -like "*Exclu*") { continue }
                if (-not $item.UnRead) { continue }
                if ($Script:ConversationsTraitees.Contains($item.ConversationID)) { continue }
                if ($item.Attachments.Count -eq 0 -and
                    $item.Subject -notmatch '(?i)(confirmation|order.?ack|sales.?order|accus.+r.+ception)') { continue }

                $resultats += [PSCustomObject]@{
                    EntryID = $item.EntryID
                    StoreID = $item.Parent.StoreID
                    Sujet   = $item.Subject
                    Recu    = $item.ReceivedTime
                }
            } catch {
            } finally {
                if ($item) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($item) | Out-Null } catch {} }
            }
        }
    } catch {
        Write-Log "WARN  Rattrapage : lecture inbox impossible : $($_.Exception.Message)"
    } finally {
        if ($items) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($items) | Out-Null } catch {} }
        if ($inbox) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($inbox) | Out-Null } catch {} }
        if ($ns)    { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ns) | Out-Null } catch {} }
    }
    return $resultats
}

function Invoke-Rattrapage {
    # Traite un lot de courriels en retard, demande depuis le dashboard.
    # Volontairement place AVANT la garde de pause : c'est une action
    # manuelle explicite, comme la reclassification (-Force), et au retour
    # de vacances le programme est souvent encore en pause automatique.
    # Un seul courriel a la fois, comme le scan normal.
    $noeud = "$FirebaseUrl/gromec_vba/rattrapage.json"
    try {
        $r = Invoke-Firebase -Uri $noeud -Method Get -TimeoutSec 10
        if ($null -eq $r -or $r -eq "null" -or -not $r.statut) { return }

        if ($r.statut -eq 'annule') {
            $Script:RattrapageDejaTentes.Clear()
            Invoke-Firebase -Uri $noeud -Method Patch -ContentType "application/json" `
                -Body '{"statut":"termine"}' -TimeoutSec 10 | Out-Null
            Write-Log "INFO  Rattrapage annule par l'utilisateur."
            return
        }

        if ($r.statut -ne 'en_attente' -and $r.statut -ne 'en_cours') { return }
        if ($null -ne $Script:ProcessVC -and -not $Script:ProcessVC.HasExited) { return }

        $dateDebut = [datetime]::MinValue; $dateFin = [datetime]::MaxValue
        try { $dateDebut = [datetime]::Parse($r.date_debut) } catch {}
        try { $dateFin = ([datetime]::Parse($r.date_fin)).AddDays(1).AddSeconds(-1) } catch {}

        $outlook = Get-OutlookInstance
        if ($null -eq $outlook) { return }
        Sync-ConversationsTraitees

        if ($r.statut -eq 'en_attente') {
            $Script:RattrapageDejaTentes.Clear()
            $lot = @(Get-CourrielsRattrapage $outlook $dateDebut $dateFin)
            Write-Log "INFO  Rattrapage demarre : $($lot.Count) courriel(s) entre $($r.date_debut) et $($r.date_fin)."
            Invoke-Firebase -Uri $noeud -Method Patch -ContentType "application/json" `
                -Body (@{ statut = 'en_cours'; total = $lot.Count; traites = 0 } | ConvertTo-Json -Compress) -TimeoutSec 10 | Out-Null
            if ($lot.Count -eq 0) {
                Invoke-Firebase -Uri $noeud -Method Patch -ContentType "application/json" `
                    -Body '{"statut":"termine","courant":"Aucun courriel a traiter"}' -TimeoutSec 10 | Out-Null
            }
            return
        }

        # statut 'en_cours' : relire la plage et prendre le premier courriel
        # encore eligible. Les courriels traites sortent d'eux-memes du lot
        # (categorie posee, marques lus), donc le rattrapage reprend tout seul
        # apres un redemarrage de SyncDTW.
        $restants = @(Get-CourrielsRattrapage $outlook $dateDebut $dateFin |
            Where-Object { -not $Script:RattrapageDejaTentes.Contains($_.EntryID) })

        if ($restants.Count -eq 0) {
            $traites = if ($r.traites) { [int]$r.traites } else { 0 }
            Write-Log "INFO  Rattrapage termine : $traites courriel(s) traite(s)."
            Invoke-Firebase -Uri $noeud -Method Patch -ContentType "application/json" `
                -Body (@{ statut = 'termine'; courant = '' } | ConvertTo-Json -Compress) -TimeoutSec 10 | Out-Null
            $Script:RattrapageDejaTentes.Clear()
            return
        }

        $suivant = $restants[0]
        $null = $Script:RattrapageDejaTentes.Add($suivant.EntryID)
        $scriptPath = Join-Path (Split-Path $PSCommandPath) "VerifierConfirmation.ps1"
        Write-Log "INFO  Rattrapage : traitement de '$($suivant.Sujet)' (recu $($suivant.Recu))."
        $Script:ProcessVC = Start-Process powershell -ArgumentList `
            "-ExecutionPolicy Bypass -WindowStyle Hidden -File `"$scriptPath`" -EntryID `"$($suivant.EntryID)`" -StoreID `"$($suivant.StoreID)`" -Force" `
            -WindowStyle Hidden -PassThru

        $traites = if ($r.traites) { [int]$r.traites } else { 0 }
        Invoke-Firebase -Uri $noeud -Method Patch -ContentType "application/json" `
            -Body (@{ traites = $traites + 1; restants = $restants.Count; courant = [string]$suivant.Sujet } | ConvertTo-Json -Compress) -TimeoutSec 10 | Out-Null
    } catch {
        Write-Log "WARN  Rattrapage : $($_.Exception.Message)"
    }
}

$Script:ProgrammeActif = $true
$Script:DernierCheckActif = [datetime]::MinValue

try {
while ($true) {
  try {
    # Flush les logs bufferises toutes les 60s
    if (((Get-Date) - $Script:DernierFlushLogs).TotalSeconds -ge 60) { Flush-Logs }

    # Heartbeat toutes les 60s
    if (((Get-Date) - $Script:DernierHeartbeat).TotalSeconds -ge 60) {
        try {
            $hb = @{ ts = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss"); v = $Script:VersionSync } | ConvertTo-Json -Compress
            $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/parametres/heartbeat.json" -Method Put -Body $hb -ContentType "application/json" -TimeoutSec 5
        } catch {}
        $Script:DernierHeartbeat = Get-Date
    }

    # Verifier le flag programme_actif toutes les 60s
    if (((Get-Date) - $Script:DernierCheckActif).TotalSeconds -ge 60) {
        try {
            $valActif = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/parametres/valeurs/programme_actif.json" -Method Get -TimeoutSec 5
            $Script:ProgrammeActif = ($valActif -ne $false)
        } catch {}
        $Script:DernierCheckActif = Get-Date
    }

    # Rattrapage : traite avant la garde de pause, pour rester disponible au
    # retour de vacances quand la reponse automatique Outlook a mis le
    # programme en pause toute seule.
    Invoke-Rattrapage

    if (-not $Script:ProgrammeActif) {
        Start-Sleep -Seconds $IntervalleSecondes
        continue
    }

    $historique = Get-HistoriqueActif

    if (((Get-Date) - $DerniereePurgeLogs).TotalHours -ge 1) {
        Invoke-PurgeVieuxLogs
        $historiqueFull = Get-Historique
        Invoke-PurgeHistoriqueTraite -Historique $historiqueFull
        $DerniereePurgeLogs = Get-Date
    }

    if ($Script:ParamActiverEnvoiRelance -and $Script:OutlookRelance) {
        try { Invoke-EnvoiRelancesAutomatiques -Outlook $Script:OutlookRelance }
        catch { Write-Log "ERREUR Invoke-EnvoiRelancesAutomatiques : $($_.Exception.Message)" }
    }

    # Scanner les courriels non traites dans la boite de reception (toutes les 120s)
    if (((Get-Date) - $Script:DernierScanInbox).TotalSeconds -ge 120) {
        $outlookScan = Get-OutlookInstance
        if ($outlookScan) { Invoke-ScanCourrielsManques -Outlook $outlookScan }
        $Script:DernierScanInbox = Get-Date
    }

    # Notes de livraison : mots-cles (transporteurs) dans les BC envoyes (toutes les 180s)
    if (((Get-Date) - $Script:DernierCheckNoteLiv).TotalSeconds -ge 180) {
        $Script:DernierCheckNoteLiv = Get-Date
        try {
            Import-NoteLivTraitees
            Sync-MotsClesLivraison
            if ($Script:MotsClesLivraison.Count -gt 0) {
                $outlookNoteLiv = Get-OutlookInstance
                $bcAvecMotsCles = @(Get-BonsCommandeEnvoyesAvecMotsCles -Outlook $outlookNoteLiv -Jours $Script:JoursNoteLiv)
                if ($bcAvecMotsCles.Count -gt 0) {
                    $companyNoteLiv = $null
                    try {
                        $companyNoteLiv = Connect-SAP
                        foreach ($bc in $bcAvecMotsCles) {
                            try {
                                $null = Set-NoteLivraison -Company $companyNoteLiv -DocNum $bc.DocNum -Note $bc.Note
                                Add-NoteLivTraitee $bc.DocNum
                            } catch {
                                Write-Log "WARN  NoteLiv PO $($bc.DocNum) : $($_.Exception.Message)" -BC $bc.DocNum
                            }
                        }
                    } finally {
                        Disconnect-SAP -Company $companyNoteLiv
                    }
                }
            }
        } catch {
            Write-Log "WARN  Erreur detection notes de livraison : $($_.Exception.Message)"
        }
    }


    # Verifier reclassifications manuelles (VBA Outlook) -- liste pour supporter plusieurs en meme temps
    try {
        $reclassifs = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/reclassifications.json" -Method Get -TimeoutSec 10
        if ($null -ne $reclassifs -and $reclassifs -ne "null") {
            foreach ($cleR in $reclassifs.PSObject.Properties.Name) {
                $reclassif = $reclassifs.$cleR
                if ($null -ne $reclassif -and $reclassif.expediteur) {
                    Invoke-TraiterReclassification -Reclassif $reclassif -CleFirebase $cleR
                }
            }
        }
    } catch {
        Write-Log "WARN  Erreur lecture noeud reclassifications : $($_.Exception.Message)"
    }

    # Verifier les entrees a reessayer (NON_TROUVE avec numeroBCManuel fourni)
    if ($null -ne $historique) {
        try {
            foreach ($cleR in $historique.PSObject.Properties.Name) {
                $entreeR = $historique.$cleR
                if ($entreeR.aReessayer -eq $true -and $entreeR.numeroBCManuel -and $entreeR.entryID) {
                    Write-Log "INFO  Reessai demande pour BC $($entreeR.numeroBCManuel) (cle: $cleR)"
                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$cleR.json" `
                        -Method Patch -Body '{"aReessayer":false,"actionRequise":false}' -ContentType "application/json" -TimeoutSec 5
                    $scriptPath = "U:\GromecOutlook\VerifierConfirmation.ps1"
                    $procR = Start-Process powershell -ArgumentList "-ExecutionPolicy Bypass -File `"$scriptPath`" -EntryID `"$($entreeR.entryID)`" -StoreID `"$($entreeR.storeID)`" -NumeroBC `"$($entreeR.numeroBCManuel)`" -Force" -WindowStyle Hidden -PassThru
                    if (-not $procR.WaitForExit(300000)) {
                        Write-Log "WARN  Reessai timeout (5 min) pour BC $($entreeR.numeroBCManuel) -- processus tue."
                        try { $procR.Kill() } catch {}
                    }
                }

                if ($entreeR.aReessayer -eq $true -and $entreeR.contestation.type -eq 'mauvais_mode' -and $entreeR.entryID) {
                    $expediteurR = $entreeR.fournisseur
                    $modeActuel = $entreeR.modeAnalyse
                    if ($modeActuel -eq "CORPS") {
                        Set-ReponseCorps -Adresse $expediteurR -VerifierCorps $false
                    } else {
                        Set-ReponseCorps -Adresse $expediteurR -VerifierCorps $true
                    }
                    Write-Log "INFO  Contestation mauvais_mode : $expediteurR mode $modeActuel -> $(if ($modeActuel -eq 'CORPS') { 'PDF' } else { 'CORPS' }) (cle: $cleR)"
                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$cleR.json" `
                        -Method Patch -Body '{"aReessayer":false}' -ContentType "application/json" -TimeoutSec 5
                    $scriptPath = "U:\GromecOutlook\VerifierConfirmation.ps1"
                    $procC = Start-Process powershell -ArgumentList "-ExecutionPolicy Bypass -File `"$scriptPath`" -EntryID `"$($entreeR.entryID)`" -StoreID `"$($entreeR.storeID)`" -Force" -WindowStyle Hidden -PassThru
                    if (-not $procC.WaitForExit(300000)) {
                        Write-Log "WARN  Contestation timeout (5 min) pour $expediteurR -- processus tue."
                        try { $procC.Kill() } catch {}
                    }
                }
            }
        } catch {
            Write-Log "WARN  Erreur verification aReessayer : $($_.Exception.Message)"
        }
    }

    if ($null -ne $historique) {
        foreach ($cle in $historique.PSObject.Properties.Name) {
            $entree = $historique.$cle

            $statut = $entree.dtw_statut
            $statutConfirm = $entree.envoyer_confirmation
            # Traiter seulement les entrees avec quelque chose a faire
            if ($statut -ne 'en_attente' -and $statut -ne 'en_cours' -and $statutConfirm -ne 'en_attente') { continue }

            # ── Confirmation fournisseur (PDF + brouillon Outlook) ──────────────
            if ($entree.envoyer_confirmation -eq 'en_attente') {
                try {
                    Invoke-EnvoyerConfirmationFournisseur -Cle $cle -Entree $entree
                } catch {
                    Write-Log "ERREUR confirmation fournisseur '$cle' : $($_.Exception.Message)"
                    Set-StatutConfirmation -Cle $cle -Statut 'erreur' -Erreur $_.Exception.Message
                }
                continue
            }

            # ── Import DTW (prix / quantites) ────────────────────────────────────
            $copierPrix    = [bool]$entree.dtw_copierPrix
            $copierQty     = [bool]$entree.dtw_copierQty
            $aLignesCochees = ($null -ne $entree.dtw_lignesCochees)
            if (-not $copierPrix -and -not $copierQty -and -not $aLignesCochees -and $statut -ne 'en_cours') { continue }

            try {
                Invoke-TraiterEntree -Cle $cle -Entree $entree
            } catch {
                Write-Log "ERREUR non geree pour '$cle' : $($_.Exception.Message)"
                Set-StatutDTW -Cle $cle -Statut 'erreur' -Erreur $_.Exception.Message
            }
        }
    }

    # ── ConfirmPO automatique via DI API pour les commandes conformes ────────
    if ($null -ne $historique) {
        $poAConfirmer = @()
        foreach ($cle in $historique.PSObject.Properties.Name) {
            $entree = $historique.$cle
            $estOK     = ($entree.statut -eq 'OK')
            $estResolu = ($entree.statut -eq 'ECART' -and $entree.resolu -eq $true)
            if (-not $estOK -and -not $estResolu) { continue }
            # Apres un echec, ne retenter qu'une fois par heure (sinon connexion SAP a chaque cycle de 20 s)
            if ($entree.syncSAPErreur -and $entree.syncSAPDate) {
                try {
                    if (((Get-Date) - [datetime]$entree.syncSAPDate).TotalMinutes -lt 60) { continue }
                } catch {}
            }
            $dejaSync = $false
            if ($entree.PSObject.Properties.Name -contains 'syncSAP') {
                $dejaSync = [bool]$entree.syncSAP
            }
            if ($dejaSync) { continue }
            $docNum = $entree.numeroCommande
            if ([string]::IsNullOrEmpty($docNum)) { continue }
            $poAConfirmer += @{ cle = $cle; docNum = $docNum }
        }

        if ($poAConfirmer.Count -gt 0) {
            $companyConfirm = $null
            try {
                $companyConfirm = Connect-SAP
                foreach ($po in $poAConfirmer) {
                    $cle = $po.cle; $docNum = $po.docNum
                    Write-Log "INFO  ConfirmPO auto : PO $docNum (cle: $cle)" -Cle $cle -BC $docNum
                    $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                    try {
                        [int]$docEntry = Get-DocEntryFromDocNum -Company $companyConfirm -DocNum $docNum
                        Set-ConfirmPO -Company $companyConfirm -DocEntry $docEntry
                        Write-Log "INFO  ConfirmPO auto : PO $docNum OK." -Cle $cle -BC $docNum
                        try {
                            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$cle.json" `
                                -Method Patch `
                                -Body (@{ syncSAP = $true; syncSAPDate = $maintenant; confirme = $true; confirme_le = $maintenant; actionRequise = $false } | ConvertTo-Json -Compress) `
                                -ContentType "application/json" -TimeoutSec 15
                        } catch {}
                    } catch {
                        Write-Log "WARN  ConfirmPO auto : PO $docNum echec : $($_.Exception.Message)" -Cle $cle -BC $docNum
                        try {
                            Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique/$cle.json" `
                                -Method Patch `
                                -Body (@{ syncSAP = $false; syncSAPDate = $maintenant; syncSAPErreur = $($_.Exception.Message) } | ConvertTo-Json -Compress) `
                                -ContentType "application/json" -TimeoutSec 15
                        } catch {}
                    }
                }
            } catch {
                Write-Log "WARN  ConfirmPO auto : connexion SAP echouee : $($_.Exception.Message)"
            } finally {
                Disconnect-SAP -Company $companyConfirm
            }
        }
    }

    # ── Queues DTW : verifiees toutes les 60s avec shallow read d'abord ────────
    $checkQueues = (((Get-Date) - $Script:DernierCheckQueues).TotalSeconds -ge 5)
    if ($checkQueues) { $Script:DernierCheckQueues = Get-Date }

    # ── Import prix depuis le dashboard (drop zone) ────────────────────────────
    if ($checkQueues) { try {
        $shallowPrix = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_prix.json?shallow=true" -Method Get -TimeoutSec 10
        $importsPrix = if ($null -ne $shallowPrix -and $shallowPrix -ne "null") { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_prix.json" -Method Get -TimeoutSec 10 } else { $null }
        if ($null -ne $importsPrix -and $importsPrix -ne "null") {
            foreach ($cleIP in $importsPrix.PSObject.Properties.Name) {
                $imp = $importsPrix.$cleIP
                if ($imp.statut -eq 'ok' -or $imp.statut -eq 'erreur') {
                    try { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_prix/$cleIP.json" -Method Delete -TimeoutSec 5 | Out-Null } catch {}
                    continue
                }
                if ($imp.statut -eq 'en_cours') {
                    Write-Log "INFO  Import prix '$($imp.fichier)' coince en_cours - nouvelle tentative."
                }
                if ($imp.statut -ne 'en_attente' -and $imp.statut -ne 'en_cours') { continue }

                # Import planifie : on saute si l'heure n'est pas encore arrivee
                if ($imp.planifie_pour) {
                    try {
                        $pp = ([string]$imp.planifie_pour).Trim()
                        $inv = [System.Globalization.CultureInfo]::InvariantCulture
                        if ($pp -match '(Z|[+-]\d{2}:?\d{2})$') {
                            # ISO avec fuseau (ex: 2027-01-04T13:00:00Z) -> heure locale
                            $datePlanifiee = [DateTimeOffset]::Parse($pp, $inv).LocalDateTime
                        } else {
                            # Heure locale (Montreal) envoyee par le dashboard
                            $formats = [string[]]@("yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.fff", "yyyy-MM-dd'T'HH:mm", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm")
                            $datePlanifiee = [datetime]::ParseExact($pp, $formats, $inv, [System.Globalization.DateTimeStyles]::None)
                        }
                        if ((Get-Date) -lt $datePlanifiee) {
                            continue
                        }
                        Write-Log "INFO  Import prix planifie '$($imp.fichier)' : heure atteinte, traitement."
                    } catch {
                        Write-Log "WARN  Import prix '$($imp.fichier)' : date planifiee invalide '$($imp.planifie_pour)', traitement immediat."
                    }
                }

                $nomFichier = $imp.fichier
                Write-Log "INFO  Import prix dashboard : $nomFichier (cle: $cleIP)"

                try {
                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_prix/$cleIP.json" `
                        -Method Patch -Body '{"statut":"en_cours"}' -ContentType "application/json" -TimeoutSec 5

                    $typeImport = if ($imp.type) { $imp.type } else { 'import_prix' }
                    $companyPrix = $null
                    try {
                        $companyPrix = Connect-SAP
                        if ($typeImport -eq 'import_prix_special') {
                            Update-SpecialPrices -Company $companyPrix -ContenuHeader $imp.contenu -ContenuLines $imp.contenu2
                        } else {
                            Update-ItemPriceLists -Company $companyPrix -Contenu $imp.contenu
                        }
                        $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                        Write-Log "INFO  Import prix dashboard : $nomFichier OK."
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_prix/$cleIP.json" `
                            -Method Patch `
                            -Body (@{ statut = 'ok'; date_traitement = $maintenant } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                    } catch {
                        $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                        Write-Log "WARN  Import prix dashboard : $nomFichier echec : $($_.Exception.Message)"
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_prix/$cleIP.json" `
                            -Method Patch `
                            -Body (@{ statut = 'erreur'; erreur = $_.Exception.Message; date_traitement = $maintenant } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                    } finally {
                        Disconnect-SAP -Company $companyPrix
                    }
                } catch {
                    Write-Log "ERREUR Import prix dashboard '$nomFichier' : $($_.Exception.Message)"
                }
            }
        }
    } catch {
        Write-Log "WARN  Erreur lecture noeud imports_prix : $($_.Exception.Message)"
    } }

    # ── Requetes SAP (lecture/ecriture depuis le dashboard) ─────────────────────
    if ($checkQueues) { try {
        $shallowQ = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries.json?shallow=true" -Method Get -TimeoutSec 10
        $queries = if ($null -ne $shallowQ -and $shallowQ -ne "null") { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries.json" -Method Get -TimeoutSec 10 } else { $null }
        if ($null -ne $queries -and $queries -ne "null") {
            foreach ($cleQ in $queries.PSObject.Properties.Name) {
              try {
                $req = $queries.$cleQ
                if ($null -eq $req -or $null -eq $req.statut) {
                    try { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries/$cleQ.json" -Method Delete -TimeoutSec 5 | Out-Null } catch {}
                    continue
                }
                if ($req.statut -ne 'en_attente') {
                    if ($req.statut -eq 'ok' -or $req.statut -eq 'erreur') {
                        $age = 999
                        if ($req.date) { try { $age = ((Get-Date) - [datetime]$req.date).TotalMinutes } catch { $age = 999 } }
                        if ($age -gt 5) { try { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries/$cleQ.json" -Method Delete -TimeoutSec 5 | Out-Null } catch {} }
                    }
                    if ($req.statut -eq 'en_cours') {
                        $age2 = 999
                        if ($req.date) { try { $age2 = ((Get-Date) - [datetime]$req.date).TotalMinutes } catch { $age2 = 999 } }
                        if ($age2 -gt 3) {
                            $errJ = @{ statut = 'erreur'; erreur = 'Timeout: requete bloquee en_cours'; date_traitement = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss") } | ConvertTo-Json -Compress
                            try { $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries/$cleQ.json" -Method Patch -Body $errJ -ContentType "application/json" -TimeoutSec 5 } catch {}
                        }
                    }
                    continue
                }
                try {
                    $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries/$cleQ.json" `
                        -Method Patch -Body '{"statut":"en_cours"}' -ContentType "application/json" -TimeoutSec 5
                    $companySQ = $null
                    try {
                        $companySQ = Connect-SAP
                        $rs = $companySQ.GetBusinessObject($BO_Recordset)
                        $sql = [string]$req.sql
                        if ($sql -notmatch '(?i)^\s*SELECT\s') { throw "Seules les requetes SELECT sont permises" }
                        if ($sql -match ';|--|/\*') { throw "Requete refusee : ';', '--' et '/*' interdits" }
                        [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, @($sql))
                        $count = [int][System.__ComObject].InvokeMember("RecordCount", [System.Reflection.BindingFlags]::GetProperty, $null, $rs, $null)
                        $rows = @()
                        $flds = [System.__ComObject].InvokeMember("Fields", [System.Reflection.BindingFlags]::GetProperty, $null, $rs, $null)
                        $nbFields = [int][System.__ComObject].InvokeMember("Count", [System.Reflection.BindingFlags]::GetProperty, $null, $flds, $null)
                        $colNames = @()
                        for ($f = 0; $f -lt $nbFields; $f++) {
                            $fld = [System.__ComObject].InvokeMember("Item", [System.Reflection.BindingFlags]::InvokeMethod, $null, $flds, @($f))
                            $colNames += [string][System.__ComObject].InvokeMember("Name", [System.Reflection.BindingFlags]::GetProperty, $null, $fld, $null)
                        }
                        $maxRows = if ($req.limite) { [Math]::Min([int]$req.limite, 5000) } else { 500 }
                        for ($i = 0; $i -lt [Math]::Min($count, $maxRows); $i++) {
                            $row = @{}
                            for ($f = 0; $f -lt $nbFields; $f++) {
                                $fld = [System.__ComObject].InvokeMember("Item", [System.Reflection.BindingFlags]::InvokeMethod, $null, $flds, @($f))
                                $val = [System.__ComObject].InvokeMember("Value", [System.Reflection.BindingFlags]::GetProperty, $null, $fld, $null)
                                $row[$colNames[$f]] = $val
                            }
                            $rows += $row
                            [System.__ComObject].InvokeMember("MoveNext", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, $null)
                        }
                        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($rs)
                        $resultJson = @{ statut = 'ok'; colonnes = $colNames; donnees = $rows; total = $count; date_traitement = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss") } | ConvertTo-Json -Compress -Depth 5
                        $resultBytes = [System.Text.Encoding]::UTF8.GetBytes($resultJson)
                        $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries/$cleQ.json" `
                            -Method Put -Body $resultBytes -ContentType "application/json; charset=utf-8" -TimeoutSec 15
                        Write-Log "INFO  Requete SAP '$cleQ' : $count resultats"
                    } catch {
                        $errJson = @{ statut = 'erreur'; erreur = $_.Exception.Message; date_traitement = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss") } | ConvertTo-Json -Compress
                        $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_queries/$cleQ.json" `
                            -Method Patch -Body $errJson -ContentType "application/json" -TimeoutSec 5
                        Write-Log "WARN  Requete SAP '$cleQ' erreur : $($_.Exception.Message)"
                    } finally {
                        Disconnect-SAP -Company $companySQ
                    }
                } catch {
                    Write-Log "ERREUR Requete SAP '$cleQ' : $($_.Exception.Message)"
                }
              } catch {
                  Write-Log "WARN  Erreur isolee requete '$cleQ' (skipped) : $($_.Exception.Message)"
              }
            }
        }
    } catch {
        Write-Log "WARN  Erreur lecture noeud sap_queries : $($_.Exception.Message)"
    } }

    # ── Mises a jour SAP (ecriture depuis le dashboard) ──────────────────────────
    if ($checkQueues) { try {
        $shallowU = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates.json?shallow=true" -Method Get -TimeoutSec 10
        $updates = if ($null -ne $shallowU -and $shallowU -ne "null") { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates.json" -Method Get -TimeoutSec 10 } else { $null }
        if ($null -ne $updates -and $updates -ne "null") {
            foreach ($cleU in $updates.PSObject.Properties.Name) {
              try {
                $upd = $updates.$cleU
                if ($null -eq $upd -or $null -eq $upd.statut) {
                    try { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates/$cleU.json" -Method Delete -TimeoutSec 5 | Out-Null } catch {}
                    continue
                }
                if ($upd.statut -ne 'en_attente') {
                    if ($upd.statut -eq 'ok' -or $upd.statut -eq 'erreur') {
                        $age = 999
                        if ($upd.date) { try { $age = ((Get-Date) - [datetime]$upd.date).TotalMinutes } catch { $age = 999 } }
                        if ($age -gt 5) { try { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates/$cleU.json" -Method Delete -TimeoutSec 5 | Out-Null } catch {} }
                    }
                    if ($upd.statut -eq 'en_cours') {
                        $age2 = 999
                        if ($upd.date) { try { $age2 = ((Get-Date) - [datetime]$upd.date).TotalMinutes } catch { $age2 = 999 } }
                        if ($age2 -gt 3) {
                            $errJ = @{ statut = 'erreur'; erreur = 'Timeout: MAJ bloquee en_cours'; date_traitement = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss") } | ConvertTo-Json -Compress
                            try { $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates/$cleU.json" -Method Patch -Body $errJ -ContentType "application/json" -TimeoutSec 5 } catch {}
                        }
                    }
                    continue
                }
                try {
                    $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates/$cleU.json" `
                        -Method Patch -Body '{"statut":"en_cours"}' -ContentType "application/json" -TimeoutSec 5
                    $companyUpd = $null
                    try {
                        $companyUpd = Connect-SAP
                        $rs = $companyUpd.GetBusinessObject($BO_Recordset)
                        $sql = [string]$upd.sql
                        # Liste blanche : seules les operations emises par outils/gestion-prix.html
                        # (Firebase est accessible publiquement, on ne fait pas confiance au SQL recu)
                        $permis = '(?i)^\s*(UPDATE\s+"(OSPP|ITM1)"\s+SET\s|INSERT\s+INTO\s+"OSPP"\s*\(|DELETE\s+FROM\s+"OSPP"\s+WHERE\s)'
                        if ($sql -notmatch $permis) { throw "Operation SQL non permise (seuls UPDATE OSPP/ITM1, INSERT OSPP, DELETE OSPP)" }
                        if ($sql -match ';|--|/\*') { throw "Operation SQL refusee : ';', '--' et '/*' interdits" }
                        [System.__ComObject].InvokeMember("DoQuery", [System.Reflection.BindingFlags]::InvokeMethod, $null, $rs, @($sql))
                        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($rs)
                        $okJson = @{ statut = 'ok'; date_traitement = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss") } | ConvertTo-Json -Compress
                        $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates/$cleU.json" `
                            -Method Patch -Body $okJson -ContentType "application/json" -TimeoutSec 5
                        Write-Log "INFO  MAJ SAP '$cleU' OK"
                    } catch {
                        $errJson = @{ statut = 'erreur'; erreur = $_.Exception.Message; date_traitement = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss") } | ConvertTo-Json -Compress
                        $null = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_updates/$cleU.json" `
                            -Method Patch -Body $errJson -ContentType "application/json" -TimeoutSec 5
                        Write-Log "WARN  MAJ SAP '$cleU' erreur : $($_.Exception.Message)"
                    } finally {
                        Disconnect-SAP -Company $companyUpd
                    }
                } catch {
                    Write-Log "ERREUR MAJ SAP '$cleU' : $($_.Exception.Message)"
                }
              } catch {
                  Write-Log "WARN  Erreur isolee MAJ '$cleU' (skipped) : $($_.Exception.Message)"
              }
            }
        }
    } catch {
        Write-Log "WARN  Erreur lecture noeud sap_updates : $($_.Exception.Message)"
    } }

    # ── Import LeadTime depuis l'outil delais-produits ──────────────────────────
    if ($checkQueues) { try {
        $shallowLT = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/leadtime_dtw.json?shallow=true" -Method Get -TimeoutSec 10
        $importsLT = if ($null -ne $shallowLT -and $shallowLT -ne "null") { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/leadtime_dtw.json" -Method Get -TimeoutSec 10 } else { $null }
        if ($null -ne $importsLT -and $importsLT -ne "null") {
            foreach ($cleLT in $importsLT.PSObject.Properties.Name) {
                $impLT = $importsLT.$cleLT
                if ($impLT.statut -eq 'en_cours') {
                    Write-Log "INFO  Import LeadTime coince en_cours - nouvelle tentative."
                }
                if ($impLT.statut -ne 'en_attente' -and $impLT.statut -ne 'en_cours') { continue }

                $nbProduits = $impLT.nbProduits
                Write-Log "INFO  Import LeadTime : $nbProduits produit(s) (cle: $cleLT)"

                $companyLT = $null
                try {
                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/leadtime_dtw/$cleLT.json" `
                        -Method Patch -Body '{"statut":"en_cours"}' -ContentType "application/json" -TimeoutSec 5

                    $companyLT = Connect-SAP
                    Update-ItemLeadTimes -Company $companyLT -Items @($impLT.items)
                    $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                    Write-Log "INFO  Import LeadTime : $nbProduits produit(s) OK."
                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/leadtime_dtw/$cleLT.json" `
                        -Method Patch `
                        -Body (@{ statut = 'ok'; date_traitement = $maintenant } | ConvertTo-Json -Compress) `
                        -ContentType "application/json" -TimeoutSec 5
                } catch {
                    $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                    Write-Log "ERREUR Import LeadTime '$cleLT' : $($_.Exception.Message)"
                    try {
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/leadtime_dtw/$cleLT.json" `
                            -Method Patch `
                            -Body (@{ statut = 'erreur'; erreur = $_.Exception.Message; date_traitement = $maintenant } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                    } catch {}
                } finally {
                    Disconnect-SAP -Company $companyLT
                }
            }
        }
    } catch {
        Write-Log "WARN  Erreur lecture noeud leadtime_dtw : $($_.Exception.Message)"
    } }

    # ── Sync ShipDate (dates de livraison confirmees par relance) ──────────────
    if ($checkQueues) { try {
        $shallowSD = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_shipdate_a_synchroniser.json?shallow=true" -Method Get -TimeoutSec 10
        $jobsShipDate = if ($null -ne $shallowSD -and $shallowSD -ne "null") { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_shipdate_a_synchroniser.json" -Method Get -TimeoutSec 10 } else { $null }
        if ($null -ne $jobsShipDate -and $jobsShipDate -ne "null") {
            $clesEnAttente = @($jobsShipDate.PSObject.Properties | Where-Object { $_.Value.statut -eq 'attente' })

            if ($clesEnAttente.Count -gt 0 -and -not $Script:ParamActiverSyncShipDate) {
                Write-Log "AVERT $($clesEnAttente.Count) date(s) de livraison en attente de synchronisation SAP, mais activer_sync_shipdate est desactive (parametres) -- aucune ecriture SAP."
            } elseif ($clesEnAttente.Count -gt 0) {
                foreach ($jobProp in $clesEnAttente) {
                    $cleSD = $jobProp.Name
                    $job = $jobProp.Value
                    $docNum = $job.docNum
                    $dateLivr = $job.date

                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_shipdate_a_synchroniser/$cleSD.json" `
                        -Method Patch -Body '{"statut":"en_cours"}' -ContentType "application/json" -TimeoutSec 5

                    $fichierCachePO = Join-Path $DossierCachePO "$docNum.json"
                    $lignesPO = @()

                    if (Test-Path $fichierCachePO) {
                        try {
                            $cachePO = Get-Content $fichierCachePO -Raw | ConvertFrom-Json
                            $lignesPO = @($cachePO.Items | ForEach-Object { [int]$_.LineNbr })
                        } catch {}
                    }

                    if ($lignesPO.Count -eq 0) {
                        # Fallback : chercher les lignes dans l'historique Firebase
                        try {
                            $histBC = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/historique.json?orderBy=%22numeroCommande%22&equalTo=%22$docNum%22" -Method Get -TimeoutSec 10
                            if ($null -ne $histBC) {
                                foreach ($clH in $histBC.PSObject.Properties.Name) {
                                    $entreeH = $histBC.$clH
                                    if ($entreeH.articles) {
                                        foreach ($art in $entreeH.articles) {
                                            if ($null -ne $art.sapLigne -and $art.sapLigne -gt 0 -and $lignesPO -notcontains [int]$art.sapLigne) {
                                                $lignesPO += [int]$art.sapLigne
                                            }
                                        }
                                    }
                                }
                            }
                            if ($lignesPO.Count -gt 0) {
                                Write-Log "INFO  Sync ShipDate BC $docNum : cache local absent, $($lignesPO.Count) ligne(s) recuperee(s) depuis l'historique Firebase." "" $docNum
                            }
                        } catch {
                            Write-Log "WARN  Sync ShipDate BC $docNum : echec lecture historique Firebase : $($_.Exception.Message)" "" $docNum
                        }
                    }

                    if ($lignesPO.Count -eq 0) {
                        Write-Log "WARN  Sync ShipDate BC $docNum : aucune ligne trouvee (cache local absent et historique Firebase vide) -- maj SAP manuelle requise." "" $docNum
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_shipdate_a_synchroniser/$cleSD.json" `
                            -Method Patch -Body (@{ statut = 'erreur'; erreur = 'Aucune ligne trouvee (cache local et historique Firebase vides) -- mise a jour manuelle requise dans SAP' } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                        continue
                    }

                    $sapCoSD = $null
                    try {
                        $sapCoSD = Connect-SAP
                        try {
                            Update-POShipDates -Company $sapCoSD -DocNum $docNum -DateLivraison $dateLivr -LignesPO $lignesPO
                        } finally {
                            Disconnect-SAP -Company $sapCoSD
                            $sapCoSD = $null
                        }
                        $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")

                        Write-Log "INFO  Sync ShipDate BC $docNum : $dateLivr applique sur $($lignesPO.Count) ligne(s) via DI API." "" $docNum
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_shipdate_a_synchroniser/$cleSD.json" `
                            -Method Patch -Body (@{ statut = 'ok'; date_traitement = $maintenant } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                    } catch {
                        $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                        Write-Log "ERREUR Sync ShipDate BC ${docNum} : $($_.Exception.Message)" "" $docNum
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/sap_shipdate_a_synchroniser/$cleSD.json" `
                            -Method Patch -Body (@{ statut = 'erreur'; erreur = $_.Exception.Message; date_traitement = $maintenant } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                    }
                }
            }
        }
    } catch {
        Write-Log "WARN  Erreur lecture noeud sap_shipdate_a_synchroniser : $($_.Exception.Message)"
    } }

    # ── Import Fullbox (PurPackUn + QryGroup26) depuis le dashboard ────────────
    if ($checkQueues) { try {
        $shallowFB = Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_fullbox.json?shallow=true" -Method Get -TimeoutSec 10
        $importsFB = if ($null -ne $shallowFB -and $shallowFB -ne "null") { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_fullbox.json" -Method Get -TimeoutSec 10 } else { $null }
        if ($null -ne $importsFB -and $importsFB -ne "null") {
            foreach ($cleFB in $importsFB.PSObject.Properties.Name) {
                $impFB = $importsFB.$cleFB
                if ($impFB.statut -eq 'ok' -or $impFB.statut -eq 'erreur') {
                    try { Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_fullbox/$cleFB.json" -Method Delete -TimeoutSec 5 | Out-Null } catch {}
                    continue
                }
                if ($impFB.statut -eq 'en_cours') {
                    Write-Log "INFO  Import Fullbox coince en_cours - nouvelle tentative."
                }
                if ($impFB.statut -ne 'en_attente' -and $impFB.statut -ne 'en_cours') { continue }

                Write-Log "INFO  Import Fullbox : $($impFB.nbArticles) article(s) (cle: $cleFB)"

                $sapCoFB = $null
                try {
                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_fullbox/$cleFB.json" `
                        -Method Patch -Body '{"statut":"en_cours"}' -ContentType "application/json" -TimeoutSec 5

                    $sapCoFB = Connect-SAP
                    try {
                        Update-ItemFullbox -Company $sapCoFB -Contenu $impFB.contenu
                    } finally {
                        Disconnect-SAP -Company $sapCoFB
                        $sapCoFB = $null
                    }
                    $maintenant = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")

                    Write-Log "INFO  Import Fullbox : OK via DI API."
                    Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_fullbox/$cleFB.json" `
                        -Method Patch `
                        -Body (@{ statut = 'ok'; date_traitement = $maintenant } | ConvertTo-Json -Compress) `
                        -ContentType "application/json" -TimeoutSec 5
                } catch {
                    Write-Log "ERREUR Import Fullbox '$cleFB' : $($_.Exception.Message)"
                    try {
                        Invoke-Firebase -Uri "$FirebaseUrl/gromec_vba/imports_fullbox/$cleFB.json" `
                            -Method Patch `
                            -Body (@{ statut = 'erreur'; erreur = $_.Exception.Message } | ConvertTo-Json -Compress) `
                            -ContentType "application/json" -TimeoutSec 5
                    } catch {}
                }
            }
        }
    } catch {
        Write-Log "WARN  Erreur lecture noeud imports_fullbox : $($_.Exception.Message)"
    } }
  } catch {
    # Filet de securite : une exception non geree ailleurs dans l'iteration ne doit
    # jamais tuer le processus (il tourne en continu, sans superviseur externe).
    Write-Log "ERREUR FATALE boucle principale (iteration ignoree) : $($_.Exception.Message)"
  }

  try { Flush-Logs } catch { Write-Host "[FLUSH CRASH] $($_.Exception.Message)" }
  try { Start-Sleep -Seconds $IntervalleSecondes } catch {}
}
} finally {
    # Arret propre (Ctrl+C, fermeture) : liberer le verrou pour la prochaine instance
    try { Flush-Logs } catch {}
    try { Remove-Item $FichierPidSync -Force -ErrorAction SilentlyContinue } catch {}
    try { $Script:MutexInstance.ReleaseMutex() } catch {}
    try { $Script:MutexInstance.Dispose() } catch {}
}
