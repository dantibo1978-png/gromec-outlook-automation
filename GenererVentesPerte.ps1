<#
  GenererVentesPerte.ps1 - Genere VentesPerte.xlsm
  Detecte les ventes a perte : tout prix de vente SAP < cout moyen magasin 10 (OITW.AvgPrice, WhsCode=10)
  Sources verifiees :
    - Listes de prix          (ITM1)
    - Prix speciaux client     (OSPP)
    - Prix speciaux par dates  (SPP1, non expires)
    - Prix speciaux par qte    (SPP2, periode non expiree)
  Onglet Recherche article : meme analyse filtree par numero d'article
  Exclus : codes commencant par PT, TA, TB, TC, TD, PR, listes de prix 1, 2, 3, 11 (Coutant moyen), articles inactifs
  Filtre groupe Gromec (3 premiers car. du nom de groupe SAP) en B2 de l'onglet Ventes a perte
  Onglet Groupes = liste de reference (code a taper en B2). Filtre optionnel par liste (onglet Listes)
#>

$xlsmPath = "U:\GromecOutlook\VentesPerte.xlsm"

# Fermer le classeur s'il est deja ouvert dans Excel (sinon Remove-Item echoue)
if ((Get-Process Excel -ErrorAction SilentlyContinue) -and (Test-Path $xlsmPath)) {
    try {
        $tmpXl = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
        foreach ($w in $tmpXl.Workbooks) {
            if ($w.FullName -eq $xlsmPath) { $w.Close($false); break }
        }
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($tmpXl) | Out-Null
    } catch {}
    Start-Sleep -Milliseconds 500
}
if (Test-Path $xlsmPath) {
    try { Remove-Item $xlsmPath -Force -ErrorAction Stop }
    catch { Write-Host "ERREUR: impossible de supprimer $xlsmPath (fichier ouvert?) : $($_.Exception.Message)"; exit 1 }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $true
$xl.DisplayAlerts = $false

$wb = $xl.Workbooks.Add()
while ($wb.Sheets.Count -gt 1) { $wb.Sheets($wb.Sheets.Count).Delete() }

# -- Feuilles --
$wsRes = $wb.Sheets(1)
$wsRes.Name = "Ventes a perte"
$wsGrp = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsRes)
$wsGrp.Name = "Groupes"
$wsLst = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsGrp)
$wsLst.Name = "Listes"
$wsArt = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsRes)
$wsArt.Name = "Recherche article"
$wsInc = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsArt)
$wsInc.Name = "Prix incoherents"

function Set-Header($ws, $row, $headers, $color) {
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $c = $ws.Cells($row, $i + 1)
        $c.Value2 = $headers[$i]
        $c.Font.Bold = $true
        $c.Interior.Color = $color
        $c.Font.Color = 0xFFFFFF
    }
}

# ===== MISE EN PAGE ONGLET RESULTATS (Ventes a perte / Recherche article) =====
function Set-ResultSheet($ws, $titre, $labelB2, $aideB2) {
    $ws.Cells(1,1).Value2 = $titre
    $ws.Cells(1,1).Font.Bold = $true
    $ws.Cells(1,1).Font.Size = 14
    $ws.Cells(2,1).Value2 = $labelB2
    $ws.Cells(2,1).Font.Bold = $true
    $ws.Cells(2,2).NumberFormat = "@"
    $ws.Cells(2,2).Interior.Color = 0xCCFFFF
    $ws.Cells(2,2).Borders.LineStyle = 1
    $ws.Cells(2,2).Font.Bold = $true
    $ws.Cells(2,3).Value2 = $aideB2
    $ws.Cells(2,3).Font.Italic = $true
    $ws.Cells(2,3).Font.Color = 0x808080
    $ws.Cells(3,1).Value2 = "Profit min %:"
    $ws.Cells(3,1).Font.Bold = $true
    $ws.Cells(3,2).Interior.Color = 0xCCFFFF
    $ws.Cells(3,2).Borders.LineStyle = 1
    $ws.Cells(3,2).Font.Bold = $true
    $ws.Cells(3,3).Value2 = "<- % de profit minimum sur cout (ex: 15 = prix < cout x 1.15). Vide = 0 (vente a perte). Orange = devise autre que `$. ROUGE = vente a perte (prix < cout retenu). Cout retenu = prix le plus recemment change: dernier prix paye ou prix fournisseur (liste 2)"
    $ws.Cells(3,3).Font.Italic = $true
    $ws.Cells(3,3).Font.Color = 0x808080

    $hdrR = @("Source","Groupe","Article","Description","Liste #","Lie a","Facteur","Prix base","Prix vente","Profit % /cout","% profit voulu","Nom liste",
              "Client","Nom client","Date debut","Date fin","Qte min","Devise","Prix Net","% marge","Cout retenu","Source cout","Date cout","Prix min","Manque `$","Sous cout","Ventes 12 mois (qte)")
    Set-Header $ws 5 $hdrR 0x00008B
    $widths = @(14,28,16,40,7,7,8,10,10,10,9,24,12,30,11,11,8,7,8,8,12,9,11,12,11,9,12)
    for ($i = 0; $i -lt $widths.Count; $i++) { $ws.Columns($i + 1).ColumnWidth = $widths[$i] }
    $ws.Columns("C:C").NumberFormat = "@"
    $ws.Columns("M:M").NumberFormat = "@"
    $ws.Columns("G:G").NumberFormat = "0.00"
    $ws.Columns("H:I").NumberFormat = "#,##0.00"
    $ws.Columns("J:J").NumberFormat = "0.00%"
    $ws.Columns("K:K").NumberFormat = "0.00"
    $ws.Columns("Q:Q").NumberFormat = "0.00"
    $ws.Columns("S:S").HorizontalAlignment = -4108
    $ws.Columns("T:T").NumberFormat = "0.00"
    $ws.Columns("U:U").NumberFormat = "#,##0.00"
    $ws.Columns("X:Y").NumberFormat = "#,##0.00"
    $ws.Columns("AA:AA").NumberFormat = "#,##0.00"
    $ws.Rows(5).Font.Bold = $true
    $ws.Rows(1).RowHeight = 30
}

Set-ResultSheet $wsRes "VENTES A PERTE - Prix de vente < Cout retenu" "Groupe Gromec:" `
    "<- code groupe, 3 premiers chiffres (ex: 716 ou 716,101). Vide = tous. Liste des codes: onglet Groupes."
Set-ResultSheet $wsArt "RECHERCHE PAR ARTICLE - Prix de vente < Cout retenu" "No article:" `
    "<- numero d'article (ex: 701096 ou 701096,701097). Memes regles que Ventes a perte, mais liste 1 incluse."
# Colonnes modifiables (F Lie a, G Facteur, H Prix Net) en vert
$wsArt.Range("F5:G5").Interior.Color = 0x008000
$wsArt.Range("I5").Interior.Color = 0x008000
$wsArt.Range("K5").Interior.Color = 0x008000
$wsArt.Range("S5:T5").Interior.Color = 0x008000
$wsRes.Range("F5:G5").Interior.Color = 0x008000
$wsRes.Range("I5").Interior.Color = 0x008000
$wsRes.Range("K5").Interior.Color = 0x008000
$wsRes.Range("S5:T5").Interior.Color = 0x008000
# Bloc couts (Recherche article) : E2:J3, sous le titre + choix de la base de calcul en I3 (liste deroulante)
$lbl = @{ "E2"="Cout moyen mag 10:"; "E3"="Dernier prix paye:"; "H2"="Prix fourn. (L2):"; "H3"="Calcul a partir de:" }
foreach ($k in $lbl.Keys) { $wsArt.Range($k).Value2 = $lbl[$k]; $wsArt.Range($k).Font.Bold = $true; $wsArt.Range($k).HorizontalAlignment = -4152 }
$wsArt.Range("AV1").Value2 = "Auto (plus recent)"
$wsArt.Range("AV2").Value2 = "Moyen"
$wsArt.Range("AV3").Value2 = "Achat"
$wsArt.Range("AV4").Value2 = "Fourn."
$wsArt.Columns("AV:AV").Hidden = $true
$wsArt.Range("I3").Value2 = "Auto (plus recent)"
$wsArt.Range("I3").Interior.Color = 0xCCFFFF
$wsArt.Range("I3").Borders.LineStyle = 1
$wsArt.Range("I3").Font.Bold = $true
try { $wsArt.Range("I3").Validation.Add(3, 1, 1, "=`$AV`$1:`$AV`$4") | Out-Null } catch { Write-Host "Liste deroulante I3 non creee: $($_.Exception.Message)" }
$wsArt.Cells(3,3).Value2 = "<- profit min % sur cout retenu (ex: 15). Toutes les listes sont affichees. Orange pale = sous le profit min (X = prix min, Y = manque). ROUGE = a perte."
$wsArt.Cells(4,6).Value2 = "Modifiable (vert) -> bouton Appliquer. Facteur: K = % profit voulu. Prix net: T = % marge (I = prix vente)."
$wsArt.Cells(4,6).Font.Italic = $true
$wsArt.Cells(4,6).Font.Color = 0x008000

# Boutons
try {
    $b1 = $wsRes.Buttons().Add($wsRes.Range("J1").Left, 2, 160, 26)
    $b1.Text = "1. Charger groupes/listes"
    $b1.OnAction = "ChargerGroupesEtListes"
    $b2 = $wsRes.Buttons().Add($wsRes.Range("J1").Left + 170, 2, 160, 26)
    $b2.Text = "2. Analyser ventes a perte"
    $b2.OnAction = "AnalyserVentesPerte"
    $b3 = $wsArt.Buttons().Add($wsArt.Range("J1").Left, 2, 160, 26)
    $b3.Text = "Rechercher article"
    $b3.OnAction = "RechercherArticle"
    $b4 = $wsArt.Buttons().Add($wsArt.Range("J1").Left + 170, 2, 200, 26)
    $b4.Text = "Appliquer modifs dans SAP"
    $b4.OnAction = "AppliquerModifsArticle"
    $b5 = $wsArt.Buttons().Add($wsArt.Range("J1").Left + 380, 2, 160, 26)
    $b5.Text = "Annuler derniere modif"
    $b5.OnAction = "AnnulerDerniereModif"
    $b6 = $wsRes.Buttons().Add($wsRes.Range("J1").Left + 340, 2, 200, 26)
    $b6.Text = "Appliquer modifs dans SAP"
    $b6.OnAction = "AppliquerModifsVentesPerte"
    $b7 = $wsRes.Buttons().Add($wsRes.Range("J1").Left + 550, 2, 160, 26)
    $b7.Text = "Annuler derniere modif"
    $b7.OnAction = "AnnulerDerniereModif"
    $b8 = $wsArt.Buttons().Add($wsArt.Range("J1").Left + 550, 2, 180, 26)
    $b8.Text = "Corriger prix incoherents"
    $b8.OnAction = "CorrigerIncoherentsArticle"
    $b10 = $wsArt.Buttons().Add($wsArt.Range("J1").Left + 740, 2, 200, 26)
    $b10.Text = "Copier structure d'un autre article"
    $b10.OnAction = "CopierStructure"
    $b11 = $wsArt.Buttons().Add($wsArt.Range("J1").Left + 950, 2, 200, 26)
    $b11.Text = "Copier structure vers d'autres"
    $b11.OnAction = "CopierStructureVers"
    $b9 = $wsRes.Buttons().Add($wsRes.Range("J1").Left + 720, 2, 180, 26)
    $b9.Text = "Corriger prix incoherents"
    $b9.OnAction = "CorrigerIncoherentsVentesPerte"
} catch {
    Write-Host "Boutons non crees (utiliser Alt+F8): $($_.Exception.Message)"
}

# ===== ONGLET PRIX INCOHERENTS =====
$wsInc.Cells(1,1).Value2 = "PRIX INCOHERENTS - prix <> prix base x facteur (toutes les listes sauf 1, 2, 3)"
$wsInc.Cells(1,1).Font.Bold = $true
$wsInc.Cells(1,1).Font.Size = 14
$wsInc.Rows(1).RowHeight = 30
$wsInc.Cells(2,1).Value2 = "Groupe Gromec:"
$wsInc.Cells(2,1).Font.Bold = $true
$wsInc.Cells(2,2).NumberFormat = "@"
$wsInc.Cells(2,2).Interior.Color = 0xCCFFFF
$wsInc.Cells(2,2).Borders.LineStyle = 1
$wsInc.Cells(2,3).Value2 = "<- code groupe (ex: 716 ou 716,101). Vide = tous les articles."
$wsInc.Cells(2,3).Font.Italic = $true
$wsInc.Cells(2,3).Font.Color = 0x808080
Set-Header $wsInc 5 @("Article","Description","Groupe","Liste #","Nom liste","Lie a","Facteur","Prix base","Prix actuel","Prix calcule","Ecart") 0x800080
$wIncW = @(14,40,28,7,28,7,8,10,10,10,9)
for ($i = 0; $i -lt $wIncW.Count; $i++) { $wsInc.Columns($i + 1).ColumnWidth = $wIncW[$i] }
$wsInc.Columns("A:A").NumberFormat = "@"
$wsInc.Columns("G:K").NumberFormat = "#,##0.00"
try {
    $bi1 = $wsInc.Buttons().Add($wsInc.Range("F1").Left, 2, 170, 26)
    $bi1.Text = "Chercher prix incoherents"
    $bi1.OnAction = "ChercherIncoherents"
    $bi2 = $wsInc.Buttons().Add($wsInc.Range("F1").Left + 180, 2, 170, 26)
    $bi2.Text = "Corriger lignes visibles"
    $bi2.OnAction = "CorrigerTousIncoherents"
    $bi3 = $wsInc.Buttons().Add($wsInc.Range("F1").Left + 360, 2, 160, 26)
    $bi3.Text = "Annuler derniere modif"
    $bi3.OnAction = "AnnulerDerniereModif"
} catch { Write-Host "Boutons Prix incoherents non crees: $($_.Exception.Message)" }

# ===== ONGLET GROUPES =====
$wsGrp.Cells(1,1).Value2 = "Liste des groupes. Taper le code (colonne A) dans la case B2 de l'onglet Ventes a perte."
$wsGrp.Cells(1,1).Font.Italic = $true
Set-Header $wsGrp 3 @("Code","Nom du groupe","Nb articles") 0x8B4513
$wsGrp.Columns("A:A").ColumnWidth = 8
$wsGrp.Columns("A:A").NumberFormat = "@"
$wsGrp.Columns("B:B").ColumnWidth = 45
$wsGrp.Columns("C:C").ColumnWidth = 11

# ===== ONGLET LISTES =====
$wsLst.Cells(1,1).Value2 = "Colonne A: X = analyser seulement ces listes (aucun X = toutes). N = ne jamais analyser cette liste."
$wsLst.Cells(1,1).Font.Italic = $true
Set-Header $wsLst 3 @("X / N","Liste #","Nom de la liste") 0x003366
$wsLst.Columns("A:A").ColumnWidth = 11
$wsLst.Columns("B:B").ColumnWidth = 8
$wsLst.Columns("C:C").ColumnWidth = 40

$wsRes.Activate()

# ========== INJECTION VBA ==========
Write-Host "Injection du code VBA..."

$vbaCode = @'
Option Explicit

Private mSapUser As String
Private mSapPass As String
Private mCoSAP As Object      ' connexion SAP reutilisable (auto-deconnexion 60s)
Private mSAPTimer As Date
Private mErreurs As String
Private mSkipManuel As Long
' Arbre des listes (Recherche article)
Private mData As Variant, mOrdre() As Long, mProf() As Long, mPos As Long, mVu() As Boolean
Private mEnfants As Object   ' "article|liste parent" -> liste d'indices (texte "i,i,i")
Private mIdx As Object       ' "article|liste" -> indice de ligne
Private mFacteur As Double   ' 1 + profit min / 100
Private Const LOG_PATH As String = "U:\GromecOutlook\VentesPerte.log"
Private Const NB_COLS As Long = 27   ' colonnes K (% profit voulu) et T (% marge) = saisie, vides au chargement
Private Const COL_KEY As Long = 40    ' colonne cachee = cle de ligne (Source|Article|Liste|Client) pour detecter un tri
Private Const COL_ORIG As Long = 41   ' colonnes cachees 41-42 = originaux F-G, 43 = S (prix net), 44 = I (prix vente)
Private Const COL_SPLN As Long = 45   ' colonne cachee = LINENUM du prix special (SPP1/SPP2), vide pour OSPP/ITM1
Private Const ROW_HDR As Long = 5
Private Const LISTE_FOURN As Long = 2   ' liste de prix = prix fournisseur
Private Const COL_TMP As Long = 30      ' colonnes temporaires 30-33 (sources de cout brutes)
Private Const WHS_COUT As String = "10"   ' magasin de reference pour le cout
Private Const LISTES_EXCLUES As String = "1,2,3,11"       ' listes ignorees - Ventes a perte (11 = Coutant moyen)
Private Const LISTES_PROTEGEES As String = "1,2,3"        ' listes jamais modifiees par les recalculs / copies
Private Const LISTES_EXCLUES_ART As String = "2,3,11"    ' listes ignorees - Recherche article (liste 1 incluse)
Private Const PREFIXES_EXCLUS As String = "'PT','TA','TB','TC','TD','PR'"   ' codes articles exclus (2 premiers caracteres)

Private Sub WriteLog(msg As String)
    On Error Resume Next
    Dim fso As Object, f As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set f = fso.OpenTextFile(LOG_PATH, 8, True)
    f.WriteLine Format(Now, "yyyy-mm-dd hh:nn:ss") & " [" & mSapUser & "] " & msg
    f.Close
End Sub

Private Function GetSAPLogin() As Boolean
    Dim fso As Object, tempHta As String, resultFile As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    tempHta = Environ("TEMP") & "\sap_login.hta"
    resultFile = Environ("TEMP") & "\sap_login_result.txt"

    If fso.FileExists(resultFile) Then fso.DeleteFile resultFile

    Dim h As String
    h = "<html><head><title>Connexion SAP</title>" & _
        "<hta:application border=""dialog"" maximizeButton=""no"" minimizeButton=""no"" scroll=""no"" />" & _
        "<style>body{font:12px Tahoma;margin:20px}td{padding:5px}input{width:160px;padding:3px}" & _
        "button{width:85px;padding:5px;cursor:pointer}</style>" & _
        "<script language=""VBScript"">" & vbCrLf & _
        "Sub DoOK()" & vbCrLf & _
        "  Dim f : Set f = CreateObject(""Scripting.FileSystemObject"").CreateTextFile(""" & resultFile & """, True)" & vbCrLf & _
        "  f.WriteLine document.getElementById(""usr"").value" & vbCrLf & _
        "  f.WriteLine document.getElementById(""pwd"").value" & vbCrLf & _
        "  f.Close : window.close" & vbCrLf & _
        "End Sub" & vbCrLf & _
        "Sub DoCancel() : window.close : End Sub" & vbCrLf & _
        "Sub DoKeyPress(k)" & vbCrLf & "  If k = 13 Then" & vbCrLf & "    Call DoOK()" & vbCrLf & "  End If" & vbCrLf & "End Sub" & vbCrLf & _
        "Sub Window_OnLoad() : window.resizeTo 350, 220 : document.getElementById(""usr"").focus : End Sub" & vbCrLf & _
        "</script></head><body>" & _
        "<table><tr><td><b>Usager</b></td><td><input id=""usr"" value=""" & mSapUser & """></td></tr>" & _
        "<tr><td><b>Mot de passe</b></td><td><input id=""pwd"" type=""password"" onkeypress=""DoKeyPress(window.event.keyCode)""></td></tr></table><br>" & _
        "<center><button onclick=""DoOK()"">OK</button>&nbsp;&nbsp;" & _
        "<button onclick=""DoCancel()"">ANNULER</button></center></body></html>"

    Dim f As Object
    Set f = fso.CreateTextFile(tempHta, True)
    f.Write h
    f.Close

    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    wsh.Run """" & tempHta & """", 1, True

    If fso.FileExists(resultFile) Then
        Set f = fso.OpenTextFile(resultFile, 1)
        mSapUser = f.ReadLine
        mSapPass = f.ReadLine
        f.Close
        fso.DeleteFile resultFile
        GetSAPLogin = True
    Else
        GetSAPLogin = False
    End If
    If fso.FileExists(tempHta) Then fso.DeleteFile tempHta
End Function

Private Function ConnectSAP() As Object
    If Not mCoSAP Is Nothing Then
        On Error Resume Next
        Dim ok As Boolean: ok = CBool(CallByName(mCoSAP, "Connected", VbGet))
        On Error GoTo 0
        If ok Then
            PlanifierDeconnexion
            Set ConnectSAP = mCoSAP
            Exit Function
        End If
        Set mCoSAP = Nothing
    End If

    If mSapUser = "" Or mSapPass = "" Then
        If Not GetSAPLogin() Then
            Set ConnectSAP = Nothing: Exit Function
        End If
    End If

    Dim company As Object
    Set company = CreateObject("SAPbobsCOM.Company")
    company.Server = "NDB@hana:30013"
    company.DbServerType = 9
    company.CompanyDB = "SAP_GROMEC_PROD"
    company.UseTrusted = False
    company.UserName = mSapUser
    company.Password = mSapPass

    Dim ret As Long
    ret = company.Connect()
    If ret <> 0 Then
        MsgBox "Connexion SAP echouee (" & ret & "): " & company.GetLastErrorDescription(), vbCritical
        mSapPass = ""
        Set ConnectSAP = Nothing: Exit Function
    End If
    Set mCoSAP = company
    PlanifierDeconnexion
    Set ConnectSAP = company
End Function

Private Sub PlanifierDeconnexion()
    On Error Resume Next
    If mSAPTimer > 0 Then Application.OnTime mSAPTimer, "DeconnecterSAPCache", , False
    On Error GoTo 0
    mSAPTimer = Now + TimeSerial(0, 1, 0)
    Application.OnTime mSAPTimer, "DeconnecterSAPCache"
End Sub

Public Sub DeconnecterSAPCache()
    If Not mCoSAP Is Nothing Then
        On Error Resume Next
        mCoSAP.Disconnect
        On Error GoTo 0
        Set mCoSAP = Nothing
    End If
    mSAPTimer = 0
End Sub

Private Function RunQuery(company As Object, sql As String) As Object
    Dim rs As Object
    Set rs = company.GetBusinessObject(300)
    CallByName rs, "DoQuery", VbMethod, sql
    Set RunQuery = rs
End Function

Private Function GF(rs As Object, fn As String) As Variant
    On Error Resume Next
    Dim flds As Object, fld As Object
    Set flds = CallByName(rs, "Fields", VbGet)
    Set fld = CallByName(flds, "Item", VbMethod, fn)
    GF = CallByName(fld, "Value", VbGet)
    If Err.Number <> 0 Then GF = ""
    On Error GoTo 0
End Function

Private Function FV(fld As Object) As Variant
    If fld Is Nothing Then FV = "": Exit Function
    FV = CallByName(fld, "Value", VbGet)
End Function

Private Function CacheField(flds As Object, fn As String) As Object
    On Error Resume Next
    Set CacheField = CallByName(flds, "Item", VbMethod, fn)
    If Err.Number <> 0 Then Set CacheField = Nothing: Err.Clear
    On Error GoTo 0
End Function

Private Function RC(rs As Object) As Long
    RC = CLng(CallByName(rs, "RecordCount", VbGet))
End Function

Private Sub MN(rs As Object)
    CallByName rs, "MoveNext", VbMethod
End Sub

Private Function Txt(v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then Txt = "" Else Txt = CStr(v)
End Function

Private Function Num(v As Variant) As Double
    If IsNumeric(v) Then Num = CDbl(v) Else Num = 0
End Function

Private Function DateVal(v As Variant) As Variant
    DateVal = ""
    If IsDate(v) Then
        If Year(CDate(v)) > 1901 Then DateVal = CDate(v)
    End If
End Function

' Liste des codes marques X (colonne A) dans un onglet, valeur en colonne colVal
Private Function Filtre(wsName As String, colVal As Long, Optional marque As String = "X") As String
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(wsName)
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, colVal).End(xlUp).Row
    Dim r As Long, s As String
    For r = 4 To lr
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = marque Then
            If IsNumeric(ws.Cells(r, colVal).Value) Then
                If s <> "" Then s = s & ","
                s = s & CLng(ws.Cells(r, colVal).Value)
            End If
        End If
    Next r
    Filtre = s
End Function

' Groupes Gromec saisis (ex: "101, 205") -> "'101','205'" (alphanumerique seulement)
Private Function GroupesGromec(v As Variant) As String
    Dim s As String: s = Txt(v)
    s = Replace(Replace(s, ";", ","), " ", ",")
    Dim parts() As String: parts = Split(s, ",")
    Dim k As Long, j As Long, t As String, ok As Boolean, res As String
    For k = LBound(parts) To UBound(parts)
        t = Trim(parts(k))
        ok = (t <> "")
        For j = 1 To Len(t)
            If Not (Mid(t, j, 1) Like "[0-9A-Za-z]") Then ok = False
        Next j
        If ok Then
            If res <> "" Then res = res & ","
            res = res & "'" & UCase(Left(t, 3)) & "'"
        End If
    Next k
    GroupesGromec = res
End Function

' ==========================================
'  CHARGER GROUPES + LISTES
' ==========================================
Public Sub ChargerGroupesEtListes()
    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub
    Application.ScreenUpdating = False
    On Error GoTo ErrCGL

    Dim wsG As Worksheet: Set wsG = ThisWorkbook.Sheets("Groupes")
    Dim wsL As Worksheet: Set wsL = ThisWorkbook.Sheets("Listes")
    Dim lr As Long, r As Long

    lr = wsG.Cells(wsG.Rows.Count, 2).End(xlUp).Row
    If lr > 3 Then wsG.Range(wsG.Cells(4, 1), wsG.Cells(lr, 4)).ClearContents
    Dim gNam As String
    Application.StatusBar = "Chargement groupes..."
    Dim rsG As Object
    Set rsG = RunQuery(co, "SELECT g.""ItmsGrpCod"", g.""ItmsGrpNam"", COUNT(i.""ItemCode"") AS ""NbItems"" " & _
        "FROM ""OITB"" g LEFT JOIN ""OITM"" i ON g.""ItmsGrpCod"" = i.""ItmsGrpCod"" " & _
        "GROUP BY g.""ItmsGrpCod"", g.""ItmsGrpNam"" ORDER BY g.""ItmsGrpNam""")
    Dim cntG As Long: cntG = RC(rsG)
    For r = 1 To cntG
        gNam = Txt(GF(rsG, "ItmsGrpNam"))
        wsG.Cells(3 + r, 1).Value = Left(gNam, 3)
        wsG.Cells(3 + r, 2).Value = gNam
        wsG.Cells(3 + r, 3).Value = GF(rsG, "NbItems")
        MN rsG
    Next r

    lr = wsL.Cells(wsL.Rows.Count, 2).End(xlUp).Row
    If lr > 3 Then wsL.Range(wsL.Cells(4, 1), wsL.Cells(lr, 3)).ClearContents
    Application.StatusBar = "Chargement listes de prix..."
    Dim rsL As Object
    Set rsL = RunQuery(co, "SELECT ""ListNum"", ""ListName"" FROM ""OPLN"" ORDER BY ""ListNum""")
    Dim cntL As Long: cntL = RC(rsL)
    For r = 1 To cntL
        wsL.Cells(3 + r, 2).Value = GF(rsL, "ListNum")
        wsL.Cells(3 + r, 3).Value = Txt(GF(rsL, "ListName"))
        MN rsL
    Next r

    WriteLog "Charge " & cntG & " groupes, " & cntL & " listes"
    MsgBox cntG & " groupes et " & cntL & " listes charges." & vbCrLf & _
           "Taper le code groupe en B2 (onglet Ventes a perte). X dans onglet Listes pour filtrer les listes.", vbInformation
    GoTo CleanCGL
ErrCGL:
    MsgBox "Erreur: " & Err.Description, vbCritical
CleanCGL:
    On Error Resume Next
    Set co = Nothing
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

' Execute une requete et ajoute les lignes au tableau resultat
Private Function AjouterResultats(co As Object, sql As String, src As String, ws As Worksheet, ByRef nextRow As Long) As Long
    Dim rs As Object
    Application.StatusBar = "Requete: " & src & "..."
    On Error Resume Next
    Set rs = RunQuery(co, sql)
    If Err.Number <> 0 Then
        mErreurs = mErreurs & vbCrLf & "- " & src & ": " & Err.Description
        WriteLog "ERREUR " & src & ": " & Err.Description & " | SQL: " & sql
        Err.Clear
        On Error GoTo 0
        AjouterResultats = 0
        Exit Function
    End If
    On Error GoTo 0

    Dim n As Long: n = RC(rs)
    AjouterResultats = n
    If n = 0 Then Exit Function

    Dim arr() As Variant: ReDim arr(1 To n, 1 To COL_SPLN)
    Dim r As Long, prix As Double, cout As Double, dern As Double, q As Variant
    ' Cache des objets Field (1 appel COM par champ au lieu de 3)
    Dim flds As Object: Set flds = CallByName(rs, "Fields", VbGet)
    Dim fPrix As Object: Set fPrix = CacheField(flds, "Prix")
    Dim fCout As Object: Set fCout = CacheField(flds, "Cout")
    Dim fGrp As Object: Set fGrp = CacheField(flds, "GrpNam")
    Dim fIC As Object: Set fIC = CacheField(flds, "ItemCode")
    Dim fIN As Object: Set fIN = CacheField(flds, "ItemName")
    Dim fLN As Object: Set fLN = CacheField(flds, "ListNum")
    Dim fLA As Object: Set fLA = CacheField(flds, "LieA")
    Dim fFac As Object: Set fFac = CacheField(flds, "Facteur")
    Dim fPN As Object: Set fPN = CacheField(flds, "PrixNet")
    Dim fLNm As Object: Set fLNm = CacheField(flds, "ListName")
    Dim fCC As Object: Set fCC = CacheField(flds, "CardCode")
    Dim fCN As Object: Set fCN = CacheField(flds, "CardName")
    Dim fFD As Object: Set fFD = CacheField(flds, "FromDate")
    Dim fTD As Object: Set fTD = CacheField(flds, "ToDate")
    Dim fQte As Object: Set fQte = CacheField(flds, "Qte")
    Dim fDev As Object: Set fDev = CacheField(flds, "Devise")
    Dim fLINE As Object: Set fLINE = CacheField(flds, "LINENUM")
    Dim fDA As Object: Set fDA = CacheField(flds, "DernAchat")
    Dim fDAD As Object: Set fDAD = CacheField(flds, "DernAchatDate")
    Dim fPF As Object: Set fPF = CacheField(flds, "PrixFourn")
    Dim fPB As Object: Set fPB = CacheField(flds, "PrixBase")
    For r = 1 To n
        prix = Num(FV(fPrix))
        cout = Num(FV(fCout))
        arr(r, 1) = src
        arr(r, 2) = Txt(FV(fGrp))
        arr(r, 3) = Txt(FV(fIC))
        arr(r, 4) = Txt(FV(fIN))
        arr(r, 5) = FV(fLN)
        arr(r, 6) = FV(fLA)
        arr(r, 7) = FV(fFac)
        arr(r, 19) = Txt(FV(fPN))
        arr(r, 12) = Txt(FV(fLNm))
        arr(r, 13) = Txt(FV(fCC))
        arr(r, 14) = Txt(FV(fCN))
        arr(r, 15) = DateVal(FV(fFD))
        arr(r, 16) = DateVal(FV(fTD))
        q = FV(fQte)
        If IsNumeric(q) And Txt(q) <> "" Then arr(r, 17) = CDbl(q) Else arr(r, 17) = ""
        arr(r, 18) = Txt(FV(fDev))
        arr(r, 9) = prix
        q = FV(fLINE)
        If IsNumeric(q) And Txt(q) <> "" Then arr(r, COL_SPLN) = CLng(q) Else arr(r, COL_SPLN) = ""
        arr(r, COL_TMP) = cout
        arr(r, COL_TMP + 1) = Num(FV(fDA))
        arr(r, COL_TMP + 2) = DateVal(FV(fDAD))
        arr(r, COL_TMP + 3) = Num(FV(fPF))
        q = FV(fPB)
        If IsNumeric(q) And Txt(q) <> "" Then arr(r, 8) = CDbl(q) Else arr(r, 8) = ""
        MN rs
        If r Mod 500 = 0 Then
            Application.StatusBar = src & ": " & r & " / " & n
            DoEvents
        End If
    Next r

    ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow + n - 1, COL_SPLN)).Value = arr
    nextRow = nextRow + n
End Function

' ==========================================
'  ANALYSER VENTES A PERTE
' ==========================================
Public Sub AnalyserVentesPerte()
    LancerAnalyse ThisWorkbook.Sheets("Ventes a perte"), False
End Sub

Public Sub RechercherArticleSilencieux()
    LancerAnalyse ThisWorkbook.Sheets("Recherche article"), True, True
End Sub

Public Sub RechercherArticle()
    LancerAnalyse ThisWorkbook.Sheets("Recherche article"), True
End Sub

' Articles saisis (ex: "701096, 701097") -> "'701096','701097'"
Private Function ArticlesSaisis(v As Variant) As String
    Dim s As String: s = Txt(v)
    s = Replace(Replace(s, ";", ","), " ", ",")
    Dim parts() As String: parts = Split(s, ",")
    Dim k As Long, t As String, res As String
    For k = LBound(parts) To UBound(parts)
        t = Trim(parts(k))
        If t <> "" Then
            If res <> "" Then res = res & ","
            res = res & "'" & Replace(t, "'", "''") & "'"
        End If
    Next k
    ArticlesSaisis = res
End Function

Private Sub LancerAnalyse(ws As Worksheet, parArticle As Boolean, Optional silencieux As Boolean = False)
    Dim gro As String, arts As String, filtreTxt As String
    If parArticle Then
        arts = ArticlesSaisis(ws.Range("B2").Value)
        If arts = "" Then MsgBox "Entrer un numero d'article en B2.", vbExclamation: Exit Sub
        filtreTxt = "Article(s): " & Replace(arts, "'", "")
    Else
        gro = GroupesGromec(ws.Range("B2").Value)
        filtreTxt = "Groupe: " & IIf(gro = "", "tous", Replace(gro, "'", ""))
    End If
    Dim pct As Double: pct = Val(Replace(Txt(ws.Range("B3").Value), ",", "."))
    If pct < 0 Then pct = 0
    mFacteur = 1 + pct / 100
    Dim sFact As String: sFact = Trim(Str(mFacteur))
    Dim lst As String: lst = Filtre("Listes", 2)
    Dim lstN As String: lstN = Filtre("Listes", 2, "N")

    Dim msg As String
    msg = filtreTxt & vbCrLf & _
          "Profit min: " & pct & " % sur cout" & vbCrLf & _
          "Listes de prix: " & IIf(lst = "", "TOUTES", lst) & IIf(lstN = "", "", "  sauf " & lstN) & vbCrLf & vbCrLf & "Lancer l'analyse?"
    If Not silencieux Then
        If MsgBox(msg, vbQuestion + vbYesNo, "Ventes a perte") <> vbYes Then Exit Sub
    End If

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub

    Dim t0 As Double: t0 = Timer
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    On Error GoTo ErrAVP
    mErreurs = ""

    ' Vider resultats precedents
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lr > ROW_HDR Then
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, COL_SPLN)).ClearContents
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, NB_COLS)).Interior.ColorIndex = xlNone
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, NB_COLS)).Font.Bold = False
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, NB_COLS)).IndentLevel = 0
    End If
    If parArticle Then
        ' Remettre l'affichage complet (colonnes B-C-D) avant la nouvelle recherche
        ws.Range("C:D").EntireColumn.Hidden = False
        ws.Cells(ROW_HDR, 2).Value = "Groupe"
        ws.Cells(1, 1).Value = "RECHERCHE PAR ARTICLE - Prix de vente < Cout retenu"
        ws.Range("F2:G3,I2:J2").ClearContents
    End If

    ' --- Morceaux SQL communs ---
    Dim selItem As String, joinItem As String, wBase As String, wLst As String
    selItem = " b.""ItmsGrpNam"" AS ""GrpNam"", i.""ItemCode"", i.""ItemName"", IFNULL(w.""AvgPrice"", 0) AS ""Cout"", i.""LastPurPrc"" AS ""DernAchat"", i.""LastPurDat"" AS ""DernAchatDate"", IFNULL(f.""Price"", 0) AS ""PrixFourn"""
    joinItem = " JOIN ""OITM"" i ON i.""ItemCode"" = x.""ItemCode""" & _
               " JOIN ""OITB"" b ON b.""ItmsGrpCod"" = i.""ItmsGrpCod""" & _
               " LEFT JOIN ""OITW"" w ON w.""ItemCode"" = i.""ItemCode"" AND w.""WhsCode"" = '" & WHS_COUT & "'" & _
               " LEFT JOIN ""ITM1"" f ON f.""ItemCode"" = i.""ItemCode"" AND f.""PriceList"" = " & LISTE_FOURN
    ' Pre-filtre large : sous au moins une des sources de cout (le cout retenu est choisi ensuite)
    Dim coutMax As String, condPrix As String
    coutMax = "GREATEST(IFNULL(w.""AvgPrice"", 0), IFNULL(i.""LastPurPrc"", 0), IFNULL(f.""Price"", 0))"
    ' Recherche article : toutes les listes de l'article (pas de filtre sur le prix)
    If Not parArticle Then condPrix = " AND x.""Price"" < " & coutMax & " * " & sFact
    wBase = " AND " & coutMax & " > 0 AND i.""SellItem"" = 'Y' AND IFNULL(i.""frozenFor"", 'N') <> 'Y'" & _
            " AND UPPER(LEFT(i.""ItemCode"", 2)) NOT IN (" & PREFIXES_EXCLUS & ")"
    If gro <> "" Then wBase = wBase & " AND LEFT(b.""ItmsGrpNam"", 3) IN (" & gro & ")"
    If arts <> "" Then wBase = wBase & " AND i.""ItemCode"" IN (" & arts & ")"
    If lst <> "" Then wLst = " AND x.""PriceList"" IN (" & lst & ")"
    If lstN <> "" Then wLst = wLst & " AND x.""PriceList"" NOT IN (" & lstN & ")"
    ' Meme filtre X / N pour les prix speciaux, sur leur liste (colonne Liste #)
    Dim wLstSp As String, wLstQte As String
    If lst <> "" Then wLstSp = " AND x.""ListNum"" IN (" & lst & ")": wLstQte = " AND d.""ListNum"" IN (" & lst & ")"
    If lstN <> "" Then
        wLstSp = wLstSp & " AND x.""ListNum"" NOT IN (" & lstN & ")"
        wLstQte = wLstQte & " AND d.""ListNum"" NOT IN (" & lstN & ")"
    End If

    Dim sql As String, nextRow As Long
    Dim n1 As Long, n2 As Long, n3 As Long, n4 As Long
    nextRow = ROW_HDR + 1

    ' 1) Listes de prix (ITM1)
    sql = "SELECT" & selItem & ", x.""PriceList"" AS ""ListNum"", x.""BasePLNum"" AS ""LieA"", x.""Factor"" AS ""Facteur"", x.""Ovrwritten"" AS ""PrixNet"", CASE WHEN x.""BasePLNum"" = -1 THEN i.""LastPurPrc"" WHEN x.""BasePLNum"" = -2 THEN i.""LstEvlPric""" & _
          " ELSE (SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = x.""ItemCode"" AND pb.""PriceList"" = x.""BasePLNum"") END AS ""PrixBase"", l.""ListName"", x.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""ITM1"" x" & joinItem & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = x.""PriceList""" & _
          " WHERE x.""Price"" > 0" & condPrix & _
          " AND x.""PriceList"" NOT IN (" & IIf(parArticle, LISTES_EXCLUES_ART, LISTES_EXCLUES) & ")" & wBase & wLst
    n1 = AjouterResultats(co, sql, "Liste de prix", ws, nextRow)

    ' 2) Prix speciaux client (OSPP)
    sql = "SELECT" & selItem & ", x.""CardCode"", c.""CardName"", x.""ListNum"", l.""ListName"", x.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""OSPP"" x" & joinItem & _
          " LEFT JOIN ""OCRD"" c ON c.""CardCode"" = x.""CardCode""" & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = x.""ListNum""" & _
          " WHERE x.""Price"" > 0" & condPrix & wBase & wLstSp
    n2 = AjouterResultats(co, sql, "Prix special", ws, nextRow)

    ' 3) Prix speciaux par periode (SPP1, non expires)
    sql = "SELECT" & selItem & ", x.""CardCode"", c.""CardName"", x.""ListNum"", l.""ListName"", x.""FromDate"", x.""ToDate""," & _
          " x.""LINENUM"", x.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""SPP1"" x" & joinItem & _
          " LEFT JOIN ""OCRD"" c ON c.""CardCode"" = x.""CardCode""" & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = x.""ListNum""" & _
          " WHERE x.""Price"" > 0" & condPrix & _
          " AND (x.""ToDate"" IS NULL OR x.""ToDate"" >= CURRENT_DATE)" & wBase & wLstSp
    n3 = AjouterResultats(co, sql, "Special periode", ws, nextRow)

    ' 4) Prix speciaux par quantite (SPP2, periode non expiree)
    sql = "SELECT" & selItem & ", x.""CardCode"", c.""CardName"", d.""ListNum"", l.""ListName"", d.""FromDate"", d.""ToDate""," & _
          " x.""SPP1LNum"" AS ""LINENUM"", x.""Amount"" AS ""Qte"", d.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""SPP2"" x" & _
          " JOIN ""SPP1"" d ON d.""ItemCode"" = x.""ItemCode"" AND d.""CardCode"" = x.""CardCode"" AND d.""LINENUM"" = x.""SPP1LNum""" & _
          joinItem & _
          " LEFT JOIN ""OCRD"" c ON c.""CardCode"" = x.""CardCode""" & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = d.""ListNum""" & _
          " WHERE x.""Price"" > 0" & condPrix & _
          " AND (d.""ToDate"" IS NULL OR d.""ToDate"" >= CURRENT_DATE)" & wBase & wLstQte
    n4 = AjouterResultats(co, sql, "Special quantite", ws, nextRow)

    Dim total As Long: total = n1 + n2 + n3 + n4
    ' Cout retenu (source la plus recente) + filtre final
    Dim baseCout As String: baseCout = "Auto"
    If parArticle Then baseCout = Trim(CStr(ws.Range("I3").Value))
    If total > 0 Then total = FinaliserCouts(co, ws, ROW_HDR + 1, ROW_HDR + total, parArticle, baseCout)
    Dim lastRow As Long: lastRow = ROW_HDR + total
    ' Recompter par source apres filtre
    n1 = 0: n2 = 0: n3 = 0: n4 = 0
    Dim rr As Long
    For rr = ROW_HDR + 1 To lastRow
        Select Case CStr(ws.Cells(rr, 1).Value)
            Case "Liste de prix": n1 = n1 + 1
            Case "Prix special": n2 = n2 + 1
            Case "Special periode": n3 = n3 + 1
            Case Else: n4 = n4 + 1
        End Select
    Next rr

    If total > 0 Then
        Dim rng As Range
        Set rng = ws.Range(ws.Cells(ROW_HDR, 1), ws.Cells(lastRow, NB_COLS))
        If parArticle Then
            ' Recherche article : arbre des listes (maitres puis listes liees)
            OrdonnerArbre ws, ROW_HDR + 1, lastRow
        Else
            rng.Sort Key1:=ws.Cells(ROW_HDR, 25), Order1:=xlDescending, Header:=xlYes
        End If
        ' Devise etrangere en orange, prix < cout retenu en rouge
        Dim r As Long, dv As String, nSous As Long, nMin As Long, nIncoh As Long
        For r = ROW_HDR + 1 To lastRow
            dv = Trim(CStr(ws.Cells(r, 18).Value))
            If CStr(ws.Cells(r, 25).Value) <> "" Then nMin = nMin + 1
            ' Recherche article : orange pale = sous le profit min (B3)
            If parArticle And CStr(ws.Cells(r, 25).Value) <> "" Then ws.Range(ws.Cells(r, 1), ws.Cells(r, NB_COLS)).Interior.Color = RGB(252, 228, 214)
            If dv <> "" And dv <> "$" Then ws.Range(ws.Cells(r, 1), ws.Cells(r, NB_COLS)).Interior.Color = RGB(255, 204, 153)
            If ws.Cells(r, 26).Value = "OUI" Then
                ws.Range(ws.Cells(r, 1), ws.Cells(r, NB_COLS)).Interior.Color = RGB(255, 150, 150)
                nSous = nSous + 1
            End If
        Next r
        If parArticle Then ColorerFamilles ws, ROW_HDR + 1, lastRow
        nIncoh = MarquerIncoherents(ws, ROW_HDR + 1, lastRow)
        If parArticle Then EnteteArticle ws, ROW_HDR + 1, lastRow
        ' Format date applique en VBA (NumberFormat via PowerShell = interprete en francais)
        ws.Range(ws.Cells(ROW_HDR + 1, 15), ws.Cells(lastRow, 16)).NumberFormat = "yyyy-mm-dd"
        ws.Range(ws.Cells(ROW_HDR + 1, 23), ws.Cells(lastRow, 23)).NumberFormat = "yyyy-mm-dd"
        ' Copie cachee des valeurs originales F-G-H (detection des modifs)
        ws.Range(ws.Cells(ROW_HDR + 1, COL_ORIG), ws.Cells(lastRow, COL_ORIG + 1)).Value = _
            ws.Range(ws.Cells(ROW_HDR + 1, 6), ws.Cells(lastRow, 7)).Value
        ws.Range(ws.Cells(ROW_HDR + 1, COL_ORIG + 2), ws.Cells(lastRow, COL_ORIG + 2)).Value = _
            ws.Range(ws.Cells(ROW_HDR + 1, 19), ws.Cells(lastRow, 19)).Value
        ws.Range(ws.Cells(ROW_HDR + 1, COL_ORIG + 3), ws.Cells(lastRow, COL_ORIG + 3)).Value = _
            ws.Range(ws.Cells(ROW_HDR + 1, 9), ws.Cells(lastRow, 9)).Value
        Dim cles() As Variant: ReDim cles(1 To total, 1 To 1)
        For r = ROW_HDR + 1 To lastRow
            cles(r - ROW_HDR, 1) = CleLigne(ws, r)
        Next r
        ws.Range(ws.Cells(ROW_HDR + 1, COL_KEY), ws.Cells(lastRow, COL_KEY)).Value = cles
        ws.Range(ws.Cells(ROW_HDR, COL_KEY), ws.Cells(ROW_HDR, COL_ORIG + 3)).Value = Array("cle", "orig F", "orig G", "orig S", "orig I")
        ws.Cells(ROW_HDR, COL_SPLN).Value = "LINENUM"
        ws.Range(ws.Cells(1, COL_KEY), ws.Cells(1, COL_SPLN)).EntireColumn.Hidden = True
        ' Filtre/tri sur tout le tableau, colonnes cachees incluses (elles suivent le tri)
        ws.Range(ws.Cells(ROW_HDR, 1), ws.Cells(lastRow, COL_SPLN)).AutoFilter
    End If

    ws.Cells(4, 1).Value = IIf(parArticle, total & " prix (" & nMin & " sous profit min " & pct & "%)", total & " prix sous cout +" & pct & "%") & "  |  Listes: " & n1 & "  Speciaux: " & n2 & _
        "  Periodes: " & n3 & "  Quantites: " & n4 & "  |  A perte: " & nSous & "  |  Prix incoherents (violet): " & nIncoh & "  |  " & filtreTxt & _
        "  |  " & Format(Now, "yyyy-mm-dd hh:nn")
    ws.Cells(4, 1).Font.Bold = True

    WriteLog "Analyse: " & total & " lignes (" & filtreTxt & " lst=" & lst & ") en " & Format(Timer - t0, "0") & "s"

    Dim fin As String
    fin = IIf(parArticle, total & " prix affiches, " & nMin & " sous le profit min de " & pct & "%", _
              total & " prix sous cout +" & pct & "% trouves") & " en " & Format(Timer - t0, "0") & " s." & vbCrLf & _
          nSous & " a perte, prix < cout retenu (lignes rouges)."
    If mErreurs <> "" Then fin = fin & vbCrLf & vbCrLf & "Requetes en erreur (voir VentesPerte.log):" & mErreurs
    If Not silencieux Or mErreurs <> "" Then MsgBox fin, IIf(mErreurs = "", vbInformation, vbExclamation), "Ventes a perte"
    GoTo CleanAVP
ErrAVP:
    MsgBox "Erreur: " & Err.Description, vbCritical
CleanAVP:
    On Error Resume Next
    Set co = Nothing
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    ws.Activate
End Sub

' Un seul article : son code, sa description et son groupe vont dans le titre (ligne 1),
' colonnes C-D cachees et colonne B videe (deja dans le titre)
Private Sub EnteteArticle(ws As Worksheet, r1 As Long, r2 As Long)
    Dim r As Long, a As String
    a = CStr(ws.Cells(r1, 3).Value)
    For r = r1 + 1 To r2
        If CStr(ws.Cells(r, 3).Value) <> a Then Exit Sub   ' plusieurs articles : affichage complet
    Next r
    ws.Cells(1, 1).Value = "ARTICLE " & a & "  -  " & CStr(ws.Cells(r1, 4).Value) & "   (Groupe " & CStr(ws.Cells(r1, 2).Value) & ")"
    ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2)).ClearContents
    ws.Cells(ROW_HDR, 2).Value = ""
    ws.Range("C:D").EntireColumn.Hidden = True
End Sub

' ==========================================
'  ARBRE DES LISTES (Recherche article)
'  Ordre : pour chaque article, listes "maitres" (prix net, ou liee a une liste absente),
'  puis leurs listes liees en dessous (en chaine), puis les prix speciaux.
' ==========================================

Private Sub OrdonnerArbre(ws As Worksheet, r1 As Long, r2 As Long)
    If r2 <= r1 Then Exit Sub
    Dim n As Long: n = r2 - r1 + 1
    mData = ws.Range(ws.Cells(r1, 1), ws.Cells(r2, NB_COLS)).Value
    ReDim mOrdre(1 To n): ReDim mProf(1 To n): ReDim mVu(1 To n): mPos = 0
    Set mEnfants = CreateObject("Scripting.Dictionary")
    Set mIdx = CreateObject("Scripting.Dictionary")
    Dim arts As Object: Set arts = CreateObject("Scripting.Dictionary")
    Dim i As Long, a As String, k As String, p As String

    For i = 1 To n
        a = CStr(mData(i, 3))
        If Not arts.Exists(a) Then arts.Add a, ""
        If CStr(mData(i, 1)) = "Liste de prix" Then mIdx(a & "|" & CStr(mData(i, 5))) = i
    Next i
    For i = 1 To n
        If CStr(mData(i, 1)) = "Liste de prix" And Not EstRacine(i) Then
            k = CStr(mData(i, 3)) & "|" & CStr(mData(i, 6))
            If mEnfants.Exists(k) Then mEnfants(k) = mEnfants(k) & "," & i Else mEnfants.Add k, CStr(i)
        End If
    Next i

    Dim ak As Variant, racines As String
    For Each ak In arts.Keys
        ' Racines de l'article, triees par no de liste
        racines = ""
        For i = 1 To n
            If CStr(mData(i, 3)) = ak And CStr(mData(i, 1)) = "Liste de prix" Then
                If EstRacine(i) Then racines = racines & IIf(racines = "", "", ",") & i
            End If
        Next i
        VisiterListe TrierParListe(racines), 0
        ' Listes non atteintes (boucle) puis prix speciaux
        For i = 1 To n
            If CStr(mData(i, 3)) = ak And Not mVu(i) And CStr(mData(i, 1)) = "Liste de prix" Then Ajouter i, 0
        Next i
        For i = 1 To n
            If CStr(mData(i, 3)) = ak And Not mVu(i) Then Ajouter i, -1
        Next i
    Next ak

    ' Reecrire dans le nouvel ordre
    Dim out() As Variant: ReDim out(1 To n, 1 To NB_COLS)
    Dim c As Long
    For i = 1 To n
        For c = 1 To NB_COLS
            out(i, c) = mData(mOrdre(i), c)
        Next c
    Next i
    ws.Range(ws.Cells(r1, 1), ws.Cells(r2, NB_COLS)).Value = out

    ' Mise en forme : retrait du nom de liste selon le niveau, maitres en gras + nb de listes liees
    Dim r As Long, nbDesc As Long
    For i = 1 To n
        r = r1 + i - 1
        If mProf(i) > 0 Then
            ws.Cells(r, 12).IndentLevel = IIf(mProf(i) * 2 > 14, 14, mProf(i) * 2)
            ws.Cells(r, 12).Value = "> " & ws.Cells(r, 12).Value
        ElseIf mProf(i) = 0 Then
            nbDesc = 0
            Dim j As Long
            For j = i + 1 To n
                If mProf(j) <= 0 Then Exit For
                nbDesc = nbDesc + 1
            Next j
            ws.Range(ws.Cells(r, 5), ws.Cells(r, 12)).Font.Bold = True
            If nbDesc > 0 Then ws.Cells(r, 12).Value = ws.Cells(r, 12).Value & "  [MAITRE: " & nbDesc & " liste(s) liee(s)]"
        End If
    Next i
End Sub

' Racine = prix net (Q = Y), ou "Lie a" absent des resultats, ou liee a elle-meme
Private Function EstRacine(i As Long) As Boolean
    Dim a As String: a = CStr(mData(i, 3))
    If UCase(Trim(CStr(mData(i, 19)))) = "Y" Then EstRacine = True: Exit Function
    If CStr(mData(i, 6)) = CStr(mData(i, 5)) Then EstRacine = True: Exit Function
    EstRacine = Not mIdx.Exists(a & "|" & CStr(mData(i, 6)))
End Function

Private Sub Ajouter(i As Long, prof As Long)
    mPos = mPos + 1
    mOrdre(mPos) = i: mProf(mPos) = prof: mVu(i) = True
End Sub

Private Sub VisiterListe(liste As String, prof As Long)
    If liste = "" Then Exit Sub
    Dim t As Variant, i As Long, k As String
    For Each t In Split(liste, ",")
        i = CLng(t)
        If Not mVu(i) Then
            Ajouter i, prof
            k = CStr(mData(i, 3)) & "|" & CStr(mData(i, 5))
            If mEnfants.Exists(k) Then VisiterListe TrierParListe(mEnfants(k)), prof + 1
        End If
    Next t
End Sub

' Trie "i,i,i" selon le no de liste (colonne 5)
Private Function TrierParListe(liste As String) As String
    If liste = "" Then Exit Function
    Dim v() As String: v = Split(liste, ",")
    Dim x As Long, y As Long, tmp As String
    For x = 0 To UBound(v) - 1
        For y = x + 1 To UBound(v)
            If Num(mData(CLng(v(y)), 5)) < Num(mData(CLng(v(x)), 5)) Then tmp = v(x): v(x) = v(y): v(y) = tmp
        Next y
    Next x
    TrierParListe = Join(v, ",")
End Function

' Bandes de couleur par famille (colonnes E a J), apres les couleurs rouge/orange
Private Sub ColorerFamilles(ws As Worksheet, r1 As Long, r2 As Long)
    Dim r As Long, fam As Long
    For r = r1 To r2
        If CStr(ws.Cells(r, 1).Value) = "Liste de prix" Then
            If ws.Cells(r, 12).IndentLevel = 0 Then fam = fam + 1
            ws.Range(ws.Cells(r, 5), ws.Cells(r, 12)).Interior.Color = IIf(fam Mod 2 = 1, RGB(221, 235, 247), RGB(226, 239, 218))
        End If
    Next r
End Sub

' ==========================================
'  COUT RETENU = la source dont le prix a change le plus recemment :
'    Achat (dernier prix paye, date = dernier achat) ou Fourn. (liste 2, date = historique AIT1/AITM).
'    Le cout moyen mag 10 change en meme temps qu'un achat -> sert seulement si aucune autre source.
'  Colonnes brutes temporaires 30-33 : cout moyen, dernier prix paye, date dernier achat, prix liste 2.
'  Garde seulement les lignes ou prix < cout retenu x (1 + profit min). Retourne le nb de lignes gardees.
' ==========================================
Private Function FinaliserCouts(co As Object, ws As Worksheet, r1 As Long, r2 As Long, Optional garderTout As Boolean = False, Optional baseCout As String = "Auto") As Long
    If r2 < r1 Then Exit Function
    Dim n As Long: n = r2 - r1 + 1
    Dim data As Variant: data = ws.Range(ws.Cells(r1, 1), ws.Cells(r2, COL_SPLN)).Value
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    Dim dv As Object: Set dv = CreateObject("Scripting.Dictionary")   ' ventes 12 mois (qte) par article
    Dim i As Long, j As Long, c As Long, lot As String, nb As Long, rs As Object, cnt As Long

    ' Date de derniere modification du prix fournisseur, par article (lots de 300)
    For i = 1 To n
        If Not d.Exists(CStr(data(i, 3))) Then d.Add CStr(data(i, 3)), ""
    Next i
    Dim cles As Variant: cles = d.Keys
    For i = 0 To d.Count - 1
        If lot <> "" Then lot = lot & ","
        lot = lot & "'" & Replace(cles(i), "'", "''") & "'"
        nb = nb + 1
        If nb = 300 Or i = d.Count - 1 Then
            Application.StatusBar = "Prix fournisseur / ventes 12 mois: " & (i + 1) & " / " & d.Count
            Set rs = RunQuery(co, "SELECT i.""ItemCode""," & _
                " COALESCE((SELECT MIN(h.""UpdateDate"") FROM ""AITM"" h WHERE h.""ItemCode"" = i.""ItemCode""" & _
                "   AND h.""LogInstanc"" > IFNULL((SELECT MAX(a.""LogInstanc"") FROM ""AIT1"" a" & _
                "     WHERE a.""ItemCode"" = i.""ItemCode"" AND a.""PriceList"" = " & LISTE_FOURN & _
                "     AND a.""Price"" <> p.""Price""), 0)), i.""UpdateDate"") AS ""DF""" & _
                " FROM ""OITM"" i JOIN ""ITM1"" p ON p.""ItemCode"" = i.""ItemCode"" AND p.""PriceList"" = " & LISTE_FOURN & _
                " WHERE i.""ItemCode"" IN (" & lot & ")")
            cnt = RC(rs)
            If cnt > 0 Then
                Dim fldsD As Object: Set fldsD = CallByName(rs, "Fields", VbGet)
                Dim fdIC As Object: Set fdIC = CacheField(fldsD, "ItemCode")
                Dim fdDF As Object: Set fdDF = CacheField(fldsD, "DF")
            End If
            For j = 1 To cnt
                d(CStr(FV(fdIC))) = DateVal(FV(fdDF))
                MN rs
            Next j
            ' Ventes des 12 derniers mois : factures - notes de credit (documents non annules)
            On Error Resume Next
            Set rs = RunQuery(co, "SELECT ""ItemCode"", SUM(""Q"") AS ""Q"" FROM (" & _
                "SELECT l.""ItemCode"", l.""Quantity"" AS ""Q"" FROM ""INV1"" l JOIN ""OINV"" h ON h.""DocEntry"" = l.""DocEntry""" & _
                " WHERE h.""CANCELED"" = 'N' AND h.""DocDate"" >= ADD_DAYS(CURRENT_DATE, -365) AND l.""ItemCode"" IN (" & lot & ")" & _
                " UNION ALL " & _
                "SELECT l.""ItemCode"", -l.""Quantity"" AS ""Q"" FROM ""RIN1"" l JOIN ""ORIN"" h ON h.""DocEntry"" = l.""DocEntry""" & _
                " WHERE h.""CANCELED"" = 'N' AND h.""DocDate"" >= ADD_DAYS(CURRENT_DATE, -365) AND l.""ItemCode"" IN (" & lot & ")" & _
                ") GROUP BY ""ItemCode""")
            If Err.Number <> 0 Then
                If InStr(mErreurs, "Ventes 12 mois") = 0 Then mErreurs = mErreurs & vbCrLf & "- Ventes 12 mois: " & Err.Description
                WriteLog "ERREUR Ventes 12 mois: " & Err.Description
                Err.Clear
            Else
                cnt = RC(rs)
                If cnt > 0 Then
                    Dim fldsV As Object: Set fldsV = CallByName(rs, "Fields", VbGet)
                    Dim fvIC As Object: Set fvIC = CacheField(fldsV, "ItemCode")
                    Dim fvQ As Object: Set fvQ = CacheField(fldsV, "Q")
                End If
                For j = 1 To cnt
                    dv(CStr(FV(fvIC))) = Num(FV(fvQ))
                    MN rs
                Next j
            End If
            On Error GoTo 0
            lot = "": nb = 0
            DoEvents
        End If
    Next i

    ' Choix du cout + filtre
    Dim out() As Variant: ReDim out(1 To n, 1 To COL_SPLN)
    Dim k As Long, prix As Double, moy As Double, ach As Double, dAch As Variant, pf As Double, dPf As Variant
    Dim cout As Double, srcC As String, dC As Variant
    For i = 1 To n
        prix = Num(data(i, 9))
        moy = Num(data(i, COL_TMP)): ach = Num(data(i, COL_TMP + 1)): dAch = data(i, COL_TMP + 2)
        pf = Num(data(i, COL_TMP + 3)): dPf = d(CStr(data(i, 3)))
        cout = 0: srcC = "": dC = ""
        If ach > 0 And pf > 0 Then
            If IsDate(dPf) And IsDate(dAch) Then
                If CDate(dPf) > CDate(dAch) Then cout = pf: srcC = "Fourn.": dC = dPf Else cout = ach: srcC = "Achat": dC = dAch
            ElseIf IsDate(dPf) Then
                cout = pf: srcC = "Fourn.": dC = dPf
            Else
                cout = ach: srcC = "Achat": dC = dAch
            End If
        ElseIf ach > 0 Then
            cout = ach: srcC = "Achat": dC = dAch
        ElseIf pf > 0 Then
            cout = pf: srcC = "Fourn.": dC = dPf
        ElseIf moy > 0 Then
            cout = moy: srcC = "Moyen": dC = ""
        End If
        ' Base de calcul imposee (Recherche article, case I3) si la source existe
        Select Case baseCout
            Case "Moyen": If moy > 0 Then cout = moy: srcC = "Moyen": dC = ""
            Case "Achat": If ach > 0 Then cout = ach: srcC = "Achat": dC = dAch
            Case "Fourn.": If pf > 0 Then cout = pf: srcC = "Fourn.": dC = dPf
        End Select
        ' Bloc d'information des couts (Recherche article, 1er article)
        If garderTout And i = 1 Then
            ' Cout moyen : pas de date propre, il change a chaque achat -> date du dernier achat
            ws.Range("F2").Value = IIf(moy > 0, moy, "-")
            If IsDate(dAch) Then ws.Range("G2").Value = CDate(dAch)
            ws.Range("F3").Value = IIf(ach > 0, ach, "-")
            If IsDate(dAch) Then ws.Range("G3").Value = CDate(dAch)
            ws.Range("I2").Value = IIf(pf > 0, pf, "-")
            If IsDate(dPf) Then ws.Range("J2").Value = CDate(dPf)
            ws.Range("F2:F3,I2").NumberFormat = "#,##0.00"
            ws.Range("F2:G3,I2:J2").Font.Bold = True
            ws.Range("G2:G3,J2").NumberFormat = "yyyy-mm-dd"
        End If
        If cout > 0 And prix > 0 And (garderTout Or prix < cout * mFacteur) Then
            k = k + 1
            For c = 1 To NB_COLS
                out(k, c) = data(i, c)
            Next c
            out(k, COL_SPLN) = data(i, COL_SPLN)
            out(k, 21) = cout
            out(k, 22) = srcC
            If IsDate(dC) Then out(k, 23) = CDate(dC) Else out(k, 23) = ""
            out(k, 24) = Round(cout * mFacteur, 2)
            If prix < cout * mFacteur Then out(k, 25) = Round(cout * mFacteur - prix, 2) Else out(k, 25) = ""
            out(k, 10) = (prix - cout) / cout
            If prix < cout Then out(k, 26) = "OUI" Else out(k, 26) = ""
            If dv.Exists(CStr(data(i, 3))) Then out(k, 27) = dv(CStr(data(i, 3))) Else out(k, 27) = 0
        End If
    Next i

    ' Reecrire : lignes gardees en haut, le reste efface (colonnes temporaires incluses)
    ws.Range(ws.Cells(r1, 1), ws.Cells(r2, COL_SPLN)).ClearContents
    If k > 0 Then ws.Range(ws.Cells(r1, 1), ws.Cells(r1 + k - 1, COL_SPLN)).Value = out
    ws.Range(ws.Cells(r1, COL_TMP), ws.Cells(r2, COL_TMP + 3)).ClearContents
    FinaliserCouts = k
End Function

' ==========================================
'  APPLIQUER MODIFS F (Lie a) / G (Facteur) / H (Prix Net) DANS SAP (ITM1)
' ==========================================
Public Sub AppliquerModifsArticle()
    ' Les listes liees gardent leur Lie a / facteur ; seul leur prix est recalcule (comme SAP)
    AppliquerModifs ThisWorkbook.Sheets("Recherche article"), True
End Sub

' Onglet Ventes a perte : meme chose (prix des listes liees recalcule)
Public Sub AppliquerModifsVentesPerte()
    AppliquerModifs ThisWorkbook.Sheets("Ventes a perte"), True
End Sub

' Ligne a facteur (Prix Net = N) dont le prix ne correspond pas a Prix base x Facteur
Private Function EstIncoherent(ws As Worksheet, r As Long) As Boolean
    If CStr(ws.Cells(r, 1).Value) <> "Liste de prix" Then Exit Function
    If UCase(Trim(CStr(ws.Cells(r, 19).Value))) <> "N" Then Exit Function
    Dim b As Double, f As Double, p As Double
    b = Num(ws.Cells(r, 8).Value2): f = Num(ws.Cells(r, 7).Value2): p = Num(ws.Cells(r, 9).Value2)
    If b <= 0 Or f <= 0 Then Exit Function
    EstIncoherent = Abs(p - Round(b * f, 2)) > 0.005
End Function

' Marque en violet les prix incoherents (colonne I). Retourne le nombre.
Private Function MarquerIncoherents(ws As Worksheet, r1 As Long, r2 As Long) As Long
    Dim r As Long
    For r = r1 To r2
        If EstIncoherent(ws, r) Then
            ws.Cells(r, 9).Interior.Color = RGB(204, 153, 255)
            MarquerIncoherents = MarquerIncoherents + 1
        End If
    Next r
End Function

' ==========================================
'  CORRIGER LES PRIX INCOHERENTS : prix = prix base (SAP) x facteur, sans changer Lie a / facteur
'  + prix des listes liees, avec sauvegarde pour annulation
' ==========================================
' ==========================================
'  ONGLET "Prix incoherents" : tous les articles / toutes les listes (sauf 1, 2, 3)
'  Ligne incoherente = liste a facteur (Manuellement non coche) dont Prix <> ROUND(prix base x facteur, 2)
' ==========================================
' Prix de base d'une ligne ITM1 alias x (sous-requetes seulement : utilisable dans SELECT et UPDATE)
Private Function BaseIncSQL() As String
    BaseIncSQL = "(CASE WHEN x.""BasePLNum"" = -1 THEN (SELECT o.""LastPurPrc"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
        " WHEN x.""BasePLNum"" = -2 THEN (SELECT o.""LstEvlPric"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
        " ELSE (SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = x.""ItemCode"" AND pb.""PriceList"" = x.""BasePLNum"") END)"
End Function

' Condition WHERE (sur ITM1 alias x) des lignes incoherentes, avec filtre groupe Gromec
Private Function CondIncSQL(gro As String) As String
    Dim b As String: b = BaseIncSQL()
    CondIncSQL = " IFNULL(x.""Ovrwritten"", 'N') <> 'Y' AND x.""Factor"" > 0 AND x.""BasePLNum"" <> 0" & _
        " AND x.""BasePLNum"" <> x.""PriceList"" AND x.""PriceList"" NOT IN (" & LISTES_PROTEGEES & ")" & _
        " AND IFNULL(" & b & ", 0) > 0 AND ABS(x.""Price"" - ROUND(" & b & " * x.""Factor"", 2)) > 0.005" & _
        " AND x.""ItemCode"" IN (SELECT i.""ItemCode"" FROM ""OITM"" i JOIN ""OITB"" g ON g.""ItmsGrpCod"" = i.""ItmsGrpCod""" & _
        "   WHERE IFNULL(i.""frozenFor"", 'N') <> 'Y' AND UPPER(LEFT(i.""ItemCode"", 2)) NOT IN (" & PREFIXES_EXCLUS & ")" & _
        IIf(gro <> "", " AND LEFT(g.""ItmsGrpNam"", 3) IN (" & gro & ")", "") & ")"
End Function

Public Sub ChercherIncoherents()
    ChercherIncoherentsInterne False
End Sub

Private Sub ChercherIncoherentsInterne(silencieux As Boolean)
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Prix incoherents")
    Dim gro As String: gro = GroupesGromec(ws.Range("B2").Value)
    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo ErrCI
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lr > ROW_HDR Then ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, 11)).ClearContents

    Application.StatusBar = "Recherche des prix incoherents..."
    Dim b As String: b = BaseIncSQL()
    Dim rs As Object
    Set rs = RunQuery(co, "SELECT x.""ItemCode"", i.""ItemName"", g.""ItmsGrpNam"", x.""PriceList"", l.""ListName""," & _
        " x.""BasePLNum"", x.""Factor"", " & b & " AS ""PB"", x.""Price"", ROUND(" & b & " * x.""Factor"", 2) AS ""PC""" & _
        " FROM ""ITM1"" x JOIN ""OITM"" i ON i.""ItemCode"" = x.""ItemCode"" JOIN ""OITB"" g ON g.""ItmsGrpCod"" = i.""ItmsGrpCod""" & _
        " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = x.""PriceList""" & _
        " WHERE" & CondIncSQL(gro) & " ORDER BY x.""ItemCode"", x.""PriceList""")
    Dim n As Long: n = RC(rs)
    If n > 0 Then
        Dim arr() As Variant: ReDim arr(1 To n, 1 To 11)
        Dim r As Long
        For r = 1 To n
            arr(r, 1) = Txt(GF(rs, "ItemCode")): arr(r, 2) = Txt(GF(rs, "ItemName")): arr(r, 3) = Txt(GF(rs, "ItmsGrpNam"))
            arr(r, 4) = GF(rs, "PriceList"): arr(r, 5) = Txt(GF(rs, "ListName")): arr(r, 6) = GF(rs, "BasePLNum")
            arr(r, 7) = Num(GF(rs, "Factor")): arr(r, 8) = Num(GF(rs, "PB")): arr(r, 9) = Num(GF(rs, "Price"))
            arr(r, 10) = Num(GF(rs, "PC")): arr(r, 11) = Round(arr(r, 10) - arr(r, 9), 2)
            MN rs
            If r Mod 500 = 0 Then Application.StatusBar = "Lecture " & r & " / " & n: DoEvents
        Next r
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(ROW_HDR + n, 11)).Value = arr
        ws.Range(ws.Cells(ROW_HDR, 1), ws.Cells(ROW_HDR + n, 11)).AutoFilter
    End If
    ws.Cells(4, 1).Value = n & " prix incoherents  |  Groupe: " & IIf(gro = "", "tous", Replace(gro, "'", "")) & _
        "  |  listes " & LISTES_PROTEGEES & " exclues  |  " & Format(Now, "yyyy-mm-dd hh:nn")
    ws.Cells(4, 1).Font.Bold = True
    WriteLog "Prix incoherents: " & n & " (groupe " & gro & ")"
    If Not silencieux Then MsgBox n & " prix incoherents trouves.", vbInformation, "Prix incoherents"
    GoTo FinCI
ErrCI:
    MsgBox "Erreur: " & Err.Description, vbCritical
FinCI:
    On Error Resume Next
    Set co = Nothing
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    ws.Activate
End Sub

' Corrige seulement les lignes PRESENTES et VISIBLES de l'onglet "Prix incoherents" :
' prix = ROUND(prix base x facteur, 2), Lie a / facteur inchanges, + prix des listes liees. Annulable.
Public Sub CorrigerTousIncoherents()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Prix incoherents")
    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow <= ROW_HDR Then MsgBox "Aucune ligne. Faire 'Chercher prix incoherents' d'abord.", vbExclamation: Exit Sub
    Dim r As Long, cles As Object: Set cles = CreateObject("Scripting.Dictionary")
    Dim cle As String
    For r = ROW_HDR + 1 To lastRow
        If Not ws.Rows(r).Hidden And Trim(CStr(ws.Cells(r, 1).Value)) <> "" And IsNumeric(ws.Cells(r, 4).Value) Then
            cle = CStr(ws.Cells(r, 1).Value) & "|" & CLng(ws.Cells(r, 4).Value)
            If Not cles.Exists(cle) Then cles.Add cle, True
        End If
    Next r
    If cles.Count = 0 Then MsgBox "Aucune ligne visible.", vbExclamation: Exit Sub
    If MsgBox("Corriger les " & cles.Count & " ligne(s) VISIBLES du tableau ?" & vbCrLf & vbCrLf & _
              "Prix = prix base x facteur (arrondi 2 decimales). Lie a et facteur inchanges." & vbCrLf & _
              "Les listes liees a ces listes suivent aussi (comme dans SAP)." & vbCrLf & _
              "Listes " & LISTES_PROTEGEES & " jamais modifiees. Annulable (bouton Annuler)." & vbCrLf & vbCrLf & "CONFIRMER?", _
              vbYesNo + vbQuestion, "Corriger prix incoherents") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub
    Dim t0 As Double: t0 = Timer

    Dim fso As Object, fU As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fU = fso.CreateTextFile(UndoPath(), True)
    fU.WriteLine "# " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " " & mSapUser
    fU.WriteLine "@" & ws.Name

    Dim total As Long, nLiees As Long, msgErr As String
    On Error Resume Next
    total = CorrigerEnMasse(co, fU, cles, nLiees)
    If Err.Number <> 0 Then msgErr = Err.Description: Err.Clear
    On Error GoTo 0
    fU.Close
    WriteLog "CORRIGE INCOHERENTS (masse): " & total & " prix dont " & nLiees & " listes liees" & IIf(msgErr <> "", " ERREUR: " & msgErr, "")
    On Error Resume Next
    Set co = Nothing
    On Error GoTo 0
    Application.StatusBar = False

    MsgBox (total - nLiees) & " prix corriges + " & nLiees & " liste(s) liee(s) recalculee(s), en " & Format(Timer - t0, "0") & " s." & _
        IIf(msgErr <> "", vbCrLf & vbCrLf & "Erreur: " & msgErr, "") & vbCrLf & vbCrLf & _
        "Bouton 'Annuler derniere modif' pour revenir en arriere.", IIf(msgErr = "", vbInformation, vbExclamation), "Corriger prix incoherents"
    ChercherIncoherentsInterne True
End Sub

' Corrige en masse une liste de cles "article|liste" puis, par vagues, leurs listes liees.
' 3 requetes par lot de 300 cles (sauvegarde, correction, listes liees) au lieu de plusieurs par ligne.
' Retourne le nb total de prix corriges ; nLiees = nb de listes liees recalculees.
Private Function CorrigerEnMasse(co As Object, fU As Object, cles As Object, ByRef nLiees As Long) As Long
    Dim condLigne As String
    condLigne = " AND IFNULL(x.""Ovrwritten"", 'N') <> 'Y' AND x.""Factor"" > 0 AND x.""BasePLNum"" <> 0" & _
                " AND x.""BasePLNum"" <> x.""PriceList"" AND x.""PriceList"" NOT IN (" & LISTES_PROTEGEES & ")" & _
                " AND IFNULL(" & BaseIncSQL() & ", 0) > 0"
    Dim vus As Object: Set vus = CreateObject("Scripting.Dictionary")
    Dim vague As Object: Set vague = cles
    Dim suivante As Object, k As Variant, lot As String, nb As Long, i As Long, keys As Variant
    Dim rs As Object, n As Long, r As Long, total As Long, numVague As Long, cle As String

    Do While vague.Count > 0 And numVague < 20
        numVague = numVague + 1
        Set suivante = CreateObject("Scripting.Dictionary")
        For Each k In vague.Keys
            If Not vus.Exists(k) Then vus.Add k, True
        Next k
        keys = vague.Keys
        lot = "": nb = 0
        For i = 0 To vague.Count - 1
            If lot <> "" Then lot = lot & ","
            lot = lot & "'" & Replace(CStr(keys(i)), "'", "''") & "'"
            nb = nb + 1
            If nb = 300 Or i = vague.Count - 1 Then
                Application.StatusBar = "Correction en masse - vague " & numVague & " (" & (i + 1) & "/" & vague.Count & ")"
                Dim w As String: w = " WHERE x.""ItemCode"" || '|' || TO_VARCHAR(x.""PriceList"") IN (" & lot & ")" & condLigne
                ' 1) Sauvegarde
                Set rs = RunQuery(co, "SELECT x.""ItemCode"", x.""PriceList"", x.""BasePLNum"", x.""Factor"", IFNULL(x.""Ovrwritten"", 'N') AS ""Ovr"", x.""Price"" FROM ""ITM1"" x" & w)
                n = RC(rs)
                For r = 1 To n
                    fU.WriteLine CStr(GF(rs, "ItemCode")) & vbTab & CLng(Num(GF(rs, "PriceList"))) & vbTab & CLng(Num(GF(rs, "BasePLNum"))) & vbTab & _
                        Trim(Str(Num(GF(rs, "Factor")))) & vbTab & CStr(GF(rs, "Ovr")) & vbTab & Trim(Str(Num(GF(rs, "Price"))))
                    MN rs
                Next r
                ' 2) Correction
                If n > 0 Then RunQuery co, "UPDATE ""ITM1"" AS x SET ""Price"" = ROUND(" & BaseIncSQL() & " * x.""Factor"", 2)" & w
                total = total + n
                If numVague > 1 Then nLiees = nLiees + n
                ' 3) Listes liees a ces listes (vague suivante)
                Set rs = RunQuery(co, "SELECT x.""ItemCode"", x.""PriceList"" FROM ""ITM1"" x" & _
                    " WHERE x.""ItemCode"" || '|' || TO_VARCHAR(x.""BasePLNum"") IN (" & lot & ")" & condLigne)
                n = RC(rs)
                For r = 1 To n
                    cle = CStr(GF(rs, "ItemCode")) & "|" & CLng(Num(GF(rs, "PriceList")))
                    If Not vus.Exists(cle) And Not suivante.Exists(cle) Then suivante.Add cle, True
                    MN rs
                Next r
                lot = "": nb = 0
                DoEvents
            End If
        Next i
        Set vague = suivante
    Loop
    CorrigerEnMasse = total
End Function


' ==========================================
'  COPIER LA STRUCTURE DE PRIX d'un article modele vers le(s) article(s) en B2
'  Meme % de profit (sur le cout retenu) pour chaque liste :
'    profit liste L du modele = prix modele / cout retenu modele - 1
'    prix cible = cout retenu cible x (1 + profit)
'  - liste en prix net sur le modele -> prix net sur la cible
'  - liste a facteur sur le modele   -> meme Lie a, facteur calcule pour obtenir le prix cible
'  - listes protegees (1, 2, 3) : jamais modifiees
' ==========================================
Public Sub CopierStructure()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Recherche article")
    Dim cibles As String: cibles = ArticlesSaisis(ws.Range("B2").Value)
    If cibles = "" Then MsgBox "Entrer le(s) article(s) cible(s) en B2.", vbExclamation: Exit Sub
    Dim src As String: src = Trim(InputBox("Copier les % de profit DE quel article (modele) ?" & vbCrLf & vbCrLf & _
        "Vers: " & Replace(cibles, "'", ""), "Copier structure de prix"))
    If src = "" Then Exit Sub
    If InStr("," & Replace(cibles, "'", "") & ",", "," & src & ",") > 0 Then MsgBox "Le modele ne peut pas etre aussi une cible.", vbExclamation: Exit Sub
    CopierProfitInterne ws, src, cibles, "Copier structure de prix"
End Sub

Public Sub CopierStructureVers()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Recherche article")
    Dim b2 As String: b2 = Trim(CStr(ws.Range("B2").Value))
    If b2 = "" Then MsgBox "Entrer l'article source en B2.", vbExclamation: Exit Sub
    If InStr(b2, ",") > 0 Or InStr(b2, ";") > 0 Then MsgBox "Un seul article source en B2.", vbExclamation: Exit Sub
    Dim saisie As String: saisie = Trim(InputBox("Copier la structure de " & b2 & " VERS quels articles?" & vbCrLf & _
        "(separer par virgule)", "Copier structure vers"))
    If saisie = "" Then Exit Sub
    Dim cibles As String: cibles = ArticlesSaisis(saisie)
    If cibles = "" Then Exit Sub
    If InStr("," & Replace(cibles, "'", "") & ",", "," & b2 & ",") > 0 Then MsgBox "La source ne peut pas etre aussi une cible.", vbExclamation: Exit Sub
    CopierProfitInterne ws, b2, cibles, "Copier structure vers"
End Sub

Private Sub CopierProfitInterne(ws As Worksheet, src As String, cibles As String, titre As String)
    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub
    On Error GoTo ErrCPI

    Dim coutM As Double, srcM As String: coutM = CoutRetenuArticle(co, src, srcM)
    If coutM <= 0 Then MsgBox "Cout retenu du modele " & src & " introuvable.", vbExclamation: GoTo FinCPI

    ' Listes du modele (hors listes protegees)
    Dim rs As Object, n As Long, i As Long, j As Long, k As Long
    Set rs = RunQuery(co, "SELECT ""PriceList"", ""Price"", ""BasePLNum"", ""Factor"", IFNULL(""Ovrwritten"", 'N') AS ""Ovr"" FROM ""ITM1""" & _
        " WHERE ""ItemCode"" = '" & Replace(src, "'", "''") & "' AND ""Price"" > 0" & _
        " AND ""PriceList"" NOT IN (" & LISTES_PROTEGEES & ")")
    n = RC(rs)
    If n = 0 Then MsgBox "Article modele " & src & " introuvable ou sans prix.", vbExclamation: GoTo FinCPI
    Dim L() As Long, Bs() As Long, Pct() As Double, net() As Boolean, fait() As Boolean
    ReDim L(1 To n): ReDim Bs(1 To n): ReDim Pct(1 To n): ReDim net(1 To n): ReDim fait(1 To n)
    For i = 1 To n
        L(i) = CLng(GF(rs, "PriceList")): Bs(i) = CLng(Num(GF(rs, "BasePLNum")))
        Pct(i) = Num(GF(rs, "Price")) / coutM - 1
        net(i) = (CStr(GF(rs, "Ovr")) = "Y" Or Bs(i) = 0 Or Num(GF(rs, "Factor")) <= 0 Or Bs(i) = L(i))
        MN rs
    Next i

    ' Ordre : une liste apres sa liste de base (si elle fait partie de la copie)
    Dim ordre() As Long, nO As Long, pas As Long, baseCopiee As Boolean, baseFaite As Boolean
    ReDim ordre(1 To n)
    For pas = 1 To n
        For i = 1 To n
            If Not fait(i) Then
                baseCopiee = False: baseFaite = True
                If Not net(i) Then
                    For j = 1 To n
                        If L(j) = Bs(i) Then baseCopiee = True: baseFaite = fait(j)
                    Next j
                End If
                If Not baseCopiee Or baseFaite Then nO = nO + 1: ordre(nO) = i: fait(i) = True
            End If
        Next i
    Next pas
    For i = 1 To n
        If Not fait(i) Then nO = nO + 1: ordre(nO) = i: fait(i) = True
    Next i

    ' Resume
    Dim lstC As Variant: lstC = Split(Replace(cibles, "'", ""), ",")
    Dim c As Variant, resumeTxt As String, coutC() As Double, srcC() As String
    ReDim coutC(0 To UBound(lstC)): ReDim srcC(0 To UBound(lstC))
    For j = 0 To UBound(lstC)
        coutC(j) = CoutRetenuArticle(co, CStr(lstC(j)), srcC(j))
        resumeTxt = resumeTxt & vbCrLf & "  cible " & lstC(j) & ": cout retenu " & Format(coutC(j), "0.00") & " (" & srcC(j) & ")" & _
            IIf(coutC(j) <= 0, "  -> IGNORE (pas de cout)", "")
    Next j
    Dim ex As String
    For k = 1 To IIf(nO > 8, 8, nO)
        i = ordre(k)
        ex = ex & vbCrLf & "  liste " & L(i) & ": " & Format(Pct(i) * 100, "0.00") & "%" & IIf(net(i), " (prix net)", " (lie a " & Bs(i) & ")")
    Next k
    If nO > 8 Then ex = ex & vbCrLf & "  ... et " & (nO - 8) & " autres"
    If MsgBox("Copier les % de profit de " & src & " (cout retenu " & Format(coutM, "0.00") & ", " & srcM & ")" & vbCrLf & _
              resumeTxt & vbCrLf & vbCrLf & n & " liste(s):" & ex & vbCrLf & vbCrLf & _
              "Listes " & LISTES_PROTEGEES & ": jamais modifiees." & vbCrLf & vbCrLf & "CONFIRMER?", _
              vbYesNo + vbQuestion, titre) <> vbYes Then GoTo FinCPI

    Dim fso As Object, fU As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fU = fso.CreateTextFile(UndoPath(), True)
    fU.WriteLine "# " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " " & mSapUser
    fU.WriteLine "@" & ws.Name
    mSkipManuel = 0

    Dim a As String, ok As Long, ko As String, nCasc As Long
    Dim prixC As Double, base As Double, fac As Double, prixL As Object, sql As String
    For j = 0 To UBound(lstC)
        If coutC(j) > 0 Then
            c = lstC(j): a = Replace(CStr(c), "'", "''")
            Set prixL = CreateObject("Scripting.Dictionary")   ' liste -> nouveau prix (cible)
            For k = 1 To nO
                i = ordre(k)
                Application.StatusBar = "Copie vers " & c & " - liste " & L(i)
                prixC = Application.WorksheetFunction.Round(coutC(j) * (1 + Pct(i)), 2)
                sql = ""
                If net(i) Then
                    sql = "UPDATE ""ITM1"" SET ""BasePLNum"" = 0, ""Factor"" = 0, ""Ovrwritten"" = 'Y', ""Price"" = " & Trim(Str(prixC)) & _
                          " WHERE ""ItemCode"" = '" & a & "' AND ""PriceList"" = " & L(i)
                Else
                    ' Prix de base de la cible : calcule dans cette copie, sinon lu dans SAP
                    If prixL.Exists(CStr(Bs(i))) Then
                        base = prixL(CStr(Bs(i)))
                    Else
                        Set rs = RunQuery(co, "SELECT " & PrixBaseSQL(Bs(i)) & " AS ""PB"" FROM ""ITM1"" T0" & _
                            " WHERE T0.""ItemCode"" = '" & a & "' AND T0.""PriceList"" = " & L(i))
                        base = Num(GF(rs, "PB"))
                    End If
                    If base <= 0 Then
                        ko = ko & vbCrLf & c & " liste " & L(i) & ": prix de base (lie a " & Bs(i) & ") = 0, non modifie"
                    Else
                        fac = Application.WorksheetFunction.Round(prixC / base, 4)
                        prixC = Application.WorksheetFunction.Round(base * fac, 2)
                        sql = "UPDATE ""ITM1"" SET ""BasePLNum"" = " & Bs(i) & ", ""Factor"" = " & Trim(Str(fac)) & _
                              ", ""Ovrwritten"" = 'N', ""Price"" = " & Trim(Str(prixC)) & _
                              " WHERE ""ItemCode"" = '" & a & "' AND ""PriceList"" = " & L(i)
                    End If
                End If
                If sql <> "" Then
                    On Error Resume Next
                    SauverAncien co, fU, CStr(c), L(i)
                    If Err.Number <> 0 Then
                        ko = ko & vbCrLf & c & " liste " & L(i) & ": sauvegarde impossible, non modifie": Err.Clear
                    Else
                        RunQuery co, sql
                        If Err.Number <> 0 Then
                            ko = ko & vbCrLf & c & " liste " & L(i) & ": " & Err.Description: Err.Clear
                        Else
                            ok = ok + 1
                            prixL(CStr(L(i))) = prixC
                        End If
                    End If
                    On Error GoTo ErrCPI
                End If
            Next k
            ' Listes de la cible liees aux listes copiees (hors copie) : recalcul du prix
            For k = 1 To nO
                On Error Resume Next
                nCasc = nCasc + Cascade(co, fU, CStr(c), L(ordre(k)))
                Err.Clear
                On Error GoTo ErrCPI
            Next k
            WriteLog "COPIE % PROFIT " & src & " -> " & c & " (" & nO & " listes, cout cible " & coutC(j) & ")"
        End If
    Next j
    fU.Close

    MsgBox ok & " prix copies (meme % de profit que " & src & ")." & IIf(ko <> "", vbCrLf & vbCrLf & "Erreurs:" & ko, "") & vbCrLf & vbCrLf & _
        "Bouton 'Annuler derniere modif' pour revenir en arriere.", IIf(ko = "", vbInformation, vbExclamation), titre
    GoTo FinCPI
ErrCPI:
    MsgBox "Erreur: " & Err.Description, vbCritical
FinCPI:
    On Error Resume Next
    Set co = Nothing
    Application.StatusBar = False
    On Error GoTo 0
    LancerAnalyse ws, True, True
End Sub

' Cout retenu d'un article (meme regle que l'analyse, mode Auto) :
' le plus recent entre dernier prix paye et prix fournisseur (liste 2) ; sinon cout moyen mag 10
Private Function CoutRetenuArticle(co As Object, art As String, ByRef source As String) As Double
    Dim a As String: a = Replace(art, "'", "''")
    Dim rs As Object
    Set rs = RunQuery(co, "SELECT IFNULL(w.""AvgPrice"", 0) AS ""MOY"", IFNULL(i.""LastPurPrc"", 0) AS ""ACH"", i.""LastPurDat"" AS ""DACH""," & _
        " IFNULL(p.""Price"", 0) AS ""PF""," & _
        " COALESCE((SELECT MIN(h.""UpdateDate"") FROM ""AITM"" h WHERE h.""ItemCode"" = i.""ItemCode""" & _
        "   AND h.""LogInstanc"" > IFNULL((SELECT MAX(x.""LogInstanc"") FROM ""AIT1"" x" & _
        "     WHERE x.""ItemCode"" = i.""ItemCode"" AND x.""PriceList"" = " & LISTE_FOURN & " AND x.""Price"" <> p.""Price""), 0)), i.""UpdateDate"") AS ""DPF""" & _
        " FROM ""OITM"" i" & _
        " LEFT JOIN ""OITW"" w ON w.""ItemCode"" = i.""ItemCode"" AND w.""WhsCode"" = '" & WHS_COUT & "'" & _
        " LEFT JOIN ""ITM1"" p ON p.""ItemCode"" = i.""ItemCode"" AND p.""PriceList"" = " & LISTE_FOURN & _
        " WHERE i.""ItemCode"" = '" & a & "'")
    source = ""
    If RC(rs) = 0 Then Exit Function
    Dim moy As Double, ach As Double, pf As Double, dAch As Variant, dPf As Variant
    moy = Num(GF(rs, "MOY")): ach = Num(GF(rs, "ACH")): pf = Num(GF(rs, "PF"))
    dAch = DateVal(GF(rs, "DACH")): dPf = DateVal(GF(rs, "DPF"))
    If ach > 0 And pf > 0 Then
        If IsDate(dPf) And IsDate(dAch) Then
            If CDate(dPf) > CDate(dAch) Then CoutRetenuArticle = pf: source = "Fourn." Else CoutRetenuArticle = ach: source = "Achat"
        ElseIf IsDate(dPf) Then
            CoutRetenuArticle = pf: source = "Fourn."
        Else
            CoutRetenuArticle = ach: source = "Achat"
        End If
    ElseIf ach > 0 Then
        CoutRetenuArticle = ach: source = "Achat"
    ElseIf pf > 0 Then
        CoutRetenuArticle = pf: source = "Fourn."
    ElseIf moy > 0 Then
        CoutRetenuArticle = moy: source = "Moyen"
    End If
End Function


Public Sub CorrigerIncoherentsArticle()
    CorrigerIncoherents ThisWorkbook.Sheets("Recherche article")
End Sub

Public Sub CorrigerIncoherentsVentesPerte()
    CorrigerIncoherents ThisWorkbook.Sheets("Ventes a perte")
End Sub

Private Sub CorrigerIncoherents(ws As Worksheet)
    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If lastRow <= ROW_HDR Then MsgBox "Aucun resultat. Faire une recherche d'abord.", vbExclamation: Exit Sub
    Dim r As Long, nb As Long, arts() As String, listes() As Long, lies() As Long, resumeTxt As String
    ReDim arts(1 To lastRow): ReDim listes(1 To lastRow): ReDim lies(1 To lastRow)
    For r = ROW_HDR + 1 To lastRow
        If Not ws.Rows(r).Hidden Then
            If EstIncoherent(ws, r) Then
                nb = nb + 1
                arts(nb) = CStr(ws.Cells(r, 3).Value): listes(nb) = CLng(ws.Cells(r, 5).Value): lies(nb) = CLng(Num(ws.Cells(r, 6).Value2))
                If nb <= 25 Then resumeTxt = resumeTxt & vbCrLf & arts(nb) & "  liste " & listes(nb) & ": " & _
                    Format(Num(ws.Cells(r, 9).Value2), "0.00") & " -> " & Format(Round(Num(ws.Cells(r, 8).Value2) * Num(ws.Cells(r, 7).Value2), 2), "0.00")
            End If
        End If
    Next r
    If nb = 0 Then MsgBox "Aucun prix incoherent (violet) dans les lignes visibles.", vbInformation: Exit Sub
    If nb > 25 Then resumeTxt = resumeTxt & vbCrLf & "... et " & (nb - 25) & " autres"
    If MsgBox(nb & " prix a recalculer (prix base x facteur, Lie a et facteur inchanges):" & resumeTxt & vbCrLf & vbCrLf & _
              "Les listes liees seront aussi recalculees." & vbCrLf & vbCrLf & "CONFIRMER?", vbYesNo + vbQuestion, "Corriger prix") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub

    Dim fso As Object, fU As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fU = fso.CreateTextFile(UndoPath(), True)
    fU.WriteLine "# " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " " & mSapUser
    fU.WriteLine "@" & ws.Name
    mSkipManuel = 0

    Dim k As Long, ok As Long, ko As String, nCasc As Long, nc As Long, rs As Object, a As String
    For k = 1 To nb
        Application.StatusBar = "Correction " & k & "/" & nb & " - " & arts(k) & " liste " & listes(k)
        a = Replace(arts(k), "'", "''")
        On Error Resume Next
        Set rs = RunQuery(co, "SELECT " & PrixBaseSQL(lies(k)) & " AS ""PB"" FROM ""ITM1"" T0" & _
            " WHERE T0.""ItemCode"" = '" & a & "' AND T0.""PriceList"" = " & listes(k))
        If Err.Number <> 0 Then
            ko = ko & vbCrLf & arts(k) & " liste " & listes(k) & ": " & Err.Description: Err.Clear
        ElseIf Num(GF(rs, "PB")) <= 0 Then
            ko = ko & vbCrLf & arts(k) & " liste " & listes(k) & ": prix de base = 0, non modifie"
        Else
            SauverAncien co, fU, arts(k), listes(k)
            If Err.Number <> 0 Then
                ko = ko & vbCrLf & arts(k) & " liste " & listes(k) & ": sauvegarde impossible, non modifie": Err.Clear
            Else
                RunQuery co, "UPDATE ""ITM1"" AS T0 SET ""Price"" = ROUND(" & PrixBaseSQL(lies(k)) & " * T0.""Factor"", 2)" & _
                    " WHERE T0.""ItemCode"" = '" & a & "' AND T0.""PriceList"" = " & listes(k) & _
                    " AND T0.""BasePLNum"" = " & lies(k) & " AND IFNULL(T0.""Ovrwritten"", 'N') <> 'Y'"
                If Err.Number <> 0 Then
                    ko = ko & vbCrLf & arts(k) & " liste " & listes(k) & ": " & Err.Description: Err.Clear
                Else
                    ok = ok + 1
                    WriteLog "CORRIGE " & arts(k) & " liste " & listes(k) & " = base " & lies(k) & " x facteur"
                    nc = 0
                    nc = Cascade(co, fU, arts(k), listes(k))
                    If Err.Number <> 0 Then ko = ko & vbCrLf & arts(k) & " listes liees a " & listes(k) & ": " & Err.Description: Err.Clear
                    nCasc = nCasc + nc
                End If
            End If
        End If
        On Error GoTo 0
    Next k
    fU.Close
    On Error Resume Next
    Set co = Nothing
    On Error GoTo 0
    Application.StatusBar = False

    MsgBox ok & " prix corriges." & vbCrLf & nCasc & " recalcul(s) de listes liees." & _
        IIf(ko <> "", vbCrLf & vbCrLf & "Erreurs:" & ko, "") & vbCrLf & vbCrLf & _
        "Bouton 'Annuler derniere modif' pour revenir en arriere.", IIf(ko = "", vbInformation, vbExclamation), "Corriger prix"
    LancerAnalyse ws, (ws.Name = "Recherche article"), True
End Sub

Private Sub AppliquerModifs(ws As Worksheet, avecCascade As Boolean)
    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If lastRow <= ROW_HDR Then MsgBox "Aucun resultat. Faire une recherche d'abord.", vbExclamation: Exit Sub

    Dim ops() As Variant, nb As Long, r As Long, k As Long
    Dim art As String, liste As Long, lie As Variant, fac As Variant, pn As String, pv As Variant, pctI As Variant, avecPct As Boolean
    Dim erreurs As String, ignores As Long, resumeTxt As String
    ReDim ops(1 To 8, 1 To lastRow)   ' 7 = % profit voulu (si facteur a calculer avec le prix de base SAP), 8 = cout retenu
    Dim spOps() As Variant, nbSp As Long, spSrc As String
    ReDim spOps(1 To 6, 1 To lastRow)  ' 1=article, 2=client, 3=table (OSPP/SPP1/SPP2), 4=LINENUM/SPP1LNum, 5=nouveau prix, 6=Amount(SPP2)

    ' Verifier que les lignes n'ont pas ete deplacees (tri) par rapport aux originaux caches
    For r = ROW_HDR + 1 To lastRow
        If CStr(ws.Cells(r, COL_KEY).Value) <> CleLigne(ws, r) Then
            MsgBox "Le tableau a ete trie ou deplace (ligne " & r & ")." & vbCrLf & _
                   "Relancer 'Rechercher article', puis refaire les modifications.", vbExclamation
            Exit Sub
        End If
    Next r

    For r = ROW_HDR + 1 To lastRow
        If Different(ws.Cells(r, 6).Value2, ws.Cells(r, COL_ORIG).Value2) Or _
           Different(ws.Cells(r, 7).Value2, ws.Cells(r, COL_ORIG + 1).Value2) Or _
           Different(ws.Cells(r, 19).Value2, ws.Cells(r, COL_ORIG + 2).Value2) Or _
           Different(ws.Cells(r, 9).Value2, ws.Cells(r, COL_ORIG + 3).Value2) Then

            spSrc = CStr(ws.Cells(r, 1).Value)
            If spSrc = "Prix special" Or spSrc = "Special periode" Or spSrc = "Special quantite" Then
                ' Prix speciaux : seul le prix (I) peut etre modifie
                If Not Different(ws.Cells(r, 9).Value2, ws.Cells(r, COL_ORIG + 3).Value2) Then
                    ignores = ignores + 1
                Else
                    pv = ws.Cells(r, 9).Value
                    If Not IsNumeric(pv) Or Trim(CStr(pv)) = "" Or CDbl(pv) <= 0 Then
                        erreurs = erreurs & vbCrLf & "Ligne " & r & ": Prix vente (I) invalide ou <= 0"
                    Else
                        nbSp = nbSp + 1
                        spOps(1, nbSp) = CStr(ws.Cells(r, 3).Value)
                        spOps(2, nbSp) = CStr(ws.Cells(r, 13).Value)
                        Select Case spSrc
                            Case "Prix special": spOps(3, nbSp) = "OSPP"
                            Case "Special periode": spOps(3, nbSp) = "SPP1"
                            Case "Special quantite": spOps(3, nbSp) = "SPP2"
                        End Select
                        spOps(4, nbSp) = ws.Cells(r, COL_SPLN).Value
                        spOps(5, nbSp) = CDbl(pv)
                        If spOps(3, nbSp) = "SPP2" Then spOps(6, nbSp) = ws.Cells(r, 17).Value
                        If nbSp <= 25 Then resumeTxt = resumeTxt & vbCrLf & spOps(1, nbSp) & "  " & spSrc & _
                            " " & spOps(2, nbSp) & " -> " & Format(CDbl(pv), "0.00")
                    End If
                End If
            ElseIf spSrc <> "Liste de prix" Then
                ignores = ignores + 1
            Else
                art = CStr(ws.Cells(r, 3).Value)
                liste = CLng(ws.Cells(r, 5).Value)
                lie = ws.Cells(r, 6).Value
                fac = ws.Cells(r, 7).Value
                pn = UCase(Trim(CStr(ws.Cells(r, 19).Value)))
                pv = ws.Cells(r, 9).Value
                pctI = ws.Cells(r, 11).Value2
                ' % profit voulu (I) present et facteur inutilisable ou Lie a change -> facteur calcule a l'application
                avecPct = False
                If IsNumeric(pctI) And Trim(CStr(pctI)) <> "" Then
                    If Different(ws.Cells(r, 6).Value2, ws.Cells(r, COL_ORIG).Value2) Or Not IsNumeric(fac) Or Trim(CStr(fac)) = "" Then
                        avecPct = True
                    ElseIf CDbl(fac) <= 0 Then
                        avecPct = True
                    End If
                End If
                If avecPct Then fac = 1   ' provisoire, remplace a l'application
                If pn <> "Y" And pn <> "N" Then
                    erreurs = erreurs & vbCrLf & "Ligne " & r & ": Prix Net (S) doit etre Y ou N"
                ElseIf pn = "Y" Then
                    If Not IsNumeric(pv) Or Trim(CStr(pv)) = "" Then
                        erreurs = erreurs & vbCrLf & "Ligne " & r & ": Prix vente (I) invalide"
                    ElseIf CDbl(pv) <= 0 Then
                        erreurs = erreurs & vbCrLf & "Ligne " & r & ": Prix vente (I) doit etre > 0"
                    Else
                        nb = nb + 1
                        ops(1, nb) = art: ops(2, nb) = liste: ops(3, nb) = 0
                        ops(4, nb) = 0: ops(5, nb) = "Y": ops(6, nb) = CDbl(pv)
                        If nb <= 25 Then resumeTxt = resumeTxt & vbCrLf & art & "  liste " & liste & _
                            " -> PRIX NET " & Format(CDbl(pv), "0.00")
                    End If
                ElseIf Different(ws.Cells(r, 9).Value2, ws.Cells(r, COL_ORIG + 3).Value2) _
                       And Not Different(ws.Cells(r, 7).Value2, ws.Cells(r, COL_ORIG + 1).Value2) Then
                    erreurs = erreurs & vbCrLf & "Ligne " & r & ": prix modifie en I -> mettre Y en S (prix net)"
                ElseIf Not IsNumeric(lie) Or Trim(CStr(lie)) = "" Then
                    erreurs = erreurs & vbCrLf & "Ligne " & r & ": 'Lie a' invalide"
                ElseIf CLng(lie) < -2 Or CLng(lie) = 0 Then
                    erreurs = erreurs & vbCrLf & "Ligne " & r & ": 'Lie a' doit etre un no de liste, -1 (dern. prix achat) ou -2 (dern. prix determine)"
                ElseIf CLng(lie) = liste Then
                    erreurs = erreurs & vbCrLf & "Ligne " & r & ": 'Lie a' = la liste elle-meme"
                ElseIf Not IsNumeric(fac) Or Trim(CStr(fac)) = "" Then
                    erreurs = erreurs & vbCrLf & "Ligne " & r & ": Facteur invalide"
                ElseIf CDbl(fac) <= 0 Then
                    erreurs = erreurs & vbCrLf & "Ligne " & r & ": Facteur doit etre > 0"
                Else
                    nb = nb + 1
                    ops(1, nb) = art: ops(2, nb) = liste: ops(3, nb) = CLng(lie)
                    ops(4, nb) = CDbl(fac): ops(5, nb) = "N": ops(6, nb) = 0
                    ops(7, nb) = "": ops(8, nb) = 0
                    If avecPct Then ops(7, nb) = CDbl(pctI): ops(8, nb) = Num(ws.Cells(r, 21).Value2)
                    If nb <= 25 Then resumeTxt = resumeTxt & vbCrLf & art & "  liste " & liste & " -> lie a " & CLng(lie) & _
                        IIf(avecPct, "  profit " & CDbl(pctI) & "% (facteur calcule)", "  x" & CDbl(fac))
                End If
            End If
        End If
    Next r

    If erreurs <> "" Then MsgBox "Corriger avant d'appliquer:" & erreurs, vbExclamation: Exit Sub
    If nb = 0 And nbSp = 0 Then
        MsgBox "Aucune modification detectee.", vbInformation
        Exit Sub
    End If
    Dim totalMod As Long: totalMod = nb + nbSp
    If totalMod > 25 Then resumeTxt = resumeTxt & vbCrLf & "... et " & (totalMod - 25) & " autres"
    If MsgBox(totalMod & " prix a modifier dans SAP (" & nb & " listes, " & nbSp & " speciaux):" & resumeTxt & vbCrLf & vbCrLf & _
              "Prix Net N = prix recalcule (prix liste de base x facteur)." & vbCrLf & _
              "Prix Net Y = Lie a 0, Facteur 0, prix = colonne I." & vbCrLf & _
              "Prix speciaux = prix modifie directement." & vbCrLf & vbCrLf & _
              "CONFIRMER?", vbYesNo + vbQuestion, "Modifier SAP") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub

    ' Nb de decimales des prix (Administration > Initialisation > Affichage), comme SAP a l'ecran
    Dim nDec As Long: nDec = 2   ' prix toujours arrondis a 2 decimales

    ' Fichier d'annulation (ecrase a chaque lot) : anciennes valeurs de chaque ligne touchee
    Dim fso As Object, fU As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fU = fso.CreateTextFile(UndoPath(), True)
    fU.WriteLine "# " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " " & mSapUser
    fU.WriteLine "@" & ws.Name
    mSkipManuel = 0

    Dim sql As String, sFac As String, ok As Long, ko As String, rsU As Object, nCasc As Long, nc As Long
    For k = 1 To nb
        Application.StatusBar = "Mise a jour " & k & "/" & nb & " - " & ops(1, k) & " liste " & ops(2, k)
        sFac = Trim(Str(ops(4, k)))
        On Error Resume Next
        SauverAncien co, fU, CStr(ops(1, k)), CLng(ops(2, k))
        If Err.Number <> 0 Then
            ' Pas de sauvegarde possible -> on ne modifie pas cette ligne
            ko = ko & vbCrLf & ops(1, k) & " liste " & ops(2, k) & ": sauvegarde impossible (" & Err.Description & "), non modifie"
            Err.Clear
            GoTo LigneSuivante
        End If
        If ops(5, k) = "N" Then
            ' Securite : ne jamais ecrire un prix a 0 si le prix de base est vide
            Set rsU = RunQuery(co, "SELECT " & PrixBaseSQL(CLng(ops(3, k))) & " AS ""PB"" FROM ""ITM1"" T0" & _
                " WHERE T0.""ItemCode"" = '" & Replace(ops(1, k), "'", "''") & "' AND T0.""PriceList"" = " & ops(2, k))
            If Num(GF(rsU, "PB")) <= 0 Then
                ko = ko & vbCrLf & ops(1, k) & " liste " & ops(2, k) & ": prix de base (lie a " & ops(3, k) & ") = 0, non modifie"
                Err.Clear
                GoTo LigneSuivante
            End If
            ' Facteur calcule depuis le % profit voulu et le prix de base lu dans SAP
            If CStr(ops(7, k)) <> "" Then
                If ops(8, k) <= 0 Then
                    ko = ko & vbCrLf & ops(1, k) & " liste " & ops(2, k) & ": cout retenu = 0, facteur non calcule"
                    Err.Clear
                    GoTo LigneSuivante
                End If
                sFac = Trim(Str(Round(ops(8, k) * (1 + ops(7, k) / 100) / Num(GF(rsU, "PB")), 2)))
            End If
            sql = "UPDATE ""ITM1"" AS T0 SET ""BasePLNum"" = " & ops(3, k) & ", ""Factor"" = " & sFac & _
                  ", ""Ovrwritten"" = 'N'" & _
                  ", ""Price"" = ROUND(" & PrixBaseSQL(CLng(ops(3, k))) & " * " & sFac & ", " & nDec & ")" & _
                  " WHERE T0.""ItemCode"" = '" & Replace(ops(1, k), "'", "''") & "' AND T0.""PriceList"" = " & ops(2, k)
        Else
            sql = "UPDATE ""ITM1"" SET ""BasePLNum"" = 0, ""Factor"" = 0, ""Ovrwritten"" = 'Y'" & _
                  ", ""Price"" = ROUND(" & Trim(Str(ops(6, k))) & ", " & nDec & ")" & _
                  " WHERE ""ItemCode"" = '" & Replace(ops(1, k), "'", "''") & "' AND ""PriceList"" = " & ops(2, k)
        End If
        Set rsU = co.GetBusinessObject(300)
        CallByName rsU, "DoQuery", VbMethod, sql
        If Err.Number <> 0 Then
            ko = ko & vbCrLf & ops(1, k) & " liste " & ops(2, k) & ": " & Err.Description
            WriteLog "MODIF ERREUR " & ops(1, k) & " liste " & ops(2, k) & ": " & Err.Description & " | " & sql
            Err.Clear
        Else
            ok = ok + 1
            WriteLog "MODIF " & ops(1, k) & " liste " & ops(2, k) & " lie=" & ops(3, k) & " fac=" & sFac & " net=" & ops(5, k) & " prix=" & ops(6, k)
            ' Recalcul des listes liees a cette liste (en chaine) - Recherche article seulement
            nc = 0
            If avecCascade Then nc = Cascade(co, fU, CStr(ops(1, k)), CLng(ops(2, k)))
            If Err.Number <> 0 Then
                ko = ko & vbCrLf & ops(1, k) & " listes liees a " & ops(2, k) & ": " & Err.Description
                WriteLog "CASCADE ERREUR " & ops(1, k) & " base " & ops(2, k) & ": " & Err.Description
                Err.Clear
            End If
            nCasc = nCasc + nc
        End If
LigneSuivante:
        On Error GoTo 0
        Set rsU = Nothing
    Next k

    ' Prix speciaux (OSPP / SPP1 / SPP2)
    Dim okSp As Long, spTable As String, spArt As String, spCli As String, spLn As Variant, spPrix As String, spW As String
    For k = 1 To nbSp
        spTable = CStr(spOps(3, k))
        spArt = CStr(spOps(1, k))
        spCli = CStr(spOps(2, k))
        spLn = spOps(4, k)
        spPrix = Trim(Str(spOps(5, k)))
        Application.StatusBar = "Prix special " & k & "/" & nbSp & " - " & spArt & " " & spCli
        On Error Resume Next
        ' Sauver ancien prix
        spW = " WHERE ""ItemCode"" = '" & Replace(spArt, "'", "''") & "' AND ""CardCode"" = '" & Replace(spCli, "'", "''") & "'"
        If spTable = "SPP1" Then
            spW = spW & " AND ""LINENUM"" = " & CLng(spLn)
        ElseIf spTable = "SPP2" Then
            spW = spW & " AND ""SPP1LNum"" = " & CLng(spLn) & " AND ""Amount"" = " & Trim(Str(CDbl(spOps(6, k))))
        End If
        Set rsU = RunQuery(co, "SELECT ""Price"" FROM """ & spTable & """" & spW)
        If RC(rsU) > 0 Then
            fU.WriteLine "SP:" & spTable & vbTab & spArt & vbTab & spCli & vbTab & _
                IIf(IsNumeric(spLn) And Trim(CStr(spLn)) <> "", CLng(spLn), "") & vbTab & _
                IIf(spTable = "SPP2", Trim(Str(CDbl(spOps(6, k)))), "") & vbTab & Trim(Str(Num(GF(rsU, "Price"))))
        End If
        ' Modifier le prix
        Set rsU = co.GetBusinessObject(300)
        CallByName rsU, "DoQuery", VbMethod, "UPDATE """ & spTable & """ SET ""Price"" = ROUND(" & spPrix & ", 2)" & spW
        If Err.Number <> 0 Then
            ko = ko & vbCrLf & spArt & " " & spTable & " " & spCli & ": " & Err.Description
            WriteLog "MODIF SP ERREUR " & spArt & " " & spTable & " " & spCli & ": " & Err.Description
            Err.Clear
        Else
            okSp = okSp + 1
            WriteLog "MODIF SP " & spArt & " " & spTable & " " & spCli & " ln=" & CStr(spLn) & " prix=" & spPrix
        End If
        On Error GoTo 0
        Set rsU = Nothing
    Next k
    fU.Close

    On Error Resume Next
    Set co = Nothing
    On Error GoTo 0
    Application.StatusBar = False

    MsgBox ok & " prix de listes modifies, " & okSp & " prix speciaux modifies." & vbCrLf & _
        IIf(avecCascade, nCasc & " liste(s) liee(s) : prix recalcule (Lie a et facteur inchanges).", "Seule la liste de chaque ligne a ete modifiee (listes liees non touchees).") & _
        IIf(mSkipManuel > 0, vbCrLf & mSkipManuel & " liste(s) liee(s) en prix manuel non touchee(s).", "") & _
        IIf(ko <> "", vbCrLf & vbCrLf & "Erreurs:" & ko, "") & vbCrLf & vbCrLf & _
        "Bouton 'Annuler derniere modif' pour revenir en arriere.", _
        IIf(ko = "", vbInformation, vbExclamation), "Modifier SAP"

    ' Recharger pour afficher les nouveaux prix
    LancerAnalyse ws, (ws.Name = "Recherche article"), True
End Sub

' Cle d'identification d'une ligne de resultat
Private Function CleLigne(ws As Worksheet, r As Long) As String
    CleLigne = CStr(ws.Cells(r, 1).Value) & "|" & CStr(ws.Cells(r, 3).Value) & "|" & _
               CStr(ws.Cells(r, 5).Value) & "|" & CStr(ws.Cells(r, 13).Value)
End Function

' Compare deux valeurs : numerique avec tolerance, sinon texte (majuscules, sans espaces)
Private Function Different(a As Variant, b As Variant) As Boolean
    If IsNumeric(a) And IsNumeric(b) And Trim(CStr(a)) <> "" And Trim(CStr(b)) <> "" Then
        Different = Abs(CDbl(a) - CDbl(b)) > 0.000001
    Else
        Different = UCase(Trim(CStr(a))) <> UCase(Trim(CStr(b)))
    End If
End Function

' Nombre de decimales des prix de la societe (OADM.PriceDec). Defaut 2 si illisible.
' Les listes n'ont pas de methode d'arrondi (OPLN.RoundSys vide) : SAP arrondit seulement a ce nb de decimales.
Private Function DecimalesPrix(co As Object) As Long
    DecimalesPrix = 2
    On Error Resume Next
    Dim rs As Object: Set rs = RunQuery(co, "SELECT ""PriceDec"" FROM ""OADM""")
    If Err.Number = 0 Then
        If RC(rs) > 0 Then
            If IsNumeric(GF(rs, "PriceDec")) And Txt(GF(rs, "PriceDec")) <> "" Then DecimalesPrix = CLng(GF(rs, "PriceDec"))
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Function

' Expression SQL du prix de base pour un UPDATE "ITM1" AS T0.
' -1 = Dernier prix d'achat (OITM.LastPurPrc), -2 = Dernier prix determine (OITM.LstEvlPric), sinon liste ITM1.
Private Function PrixBaseSQL(base As Long) As String
    Select Case base
        Case -1
            PrixBaseSQL = "IFNULL((SELECT I.""LastPurPrc"" FROM ""OITM"" I WHERE I.""ItemCode"" = T0.""ItemCode""), 0)"
        Case -2
            PrixBaseSQL = "IFNULL((SELECT I.""LstEvlPric"" FROM ""OITM"" I WHERE I.""ItemCode"" = T0.""ItemCode""), 0)"
        Case Else
            PrixBaseSQL = "IFNULL((SELECT T1.""Price"" FROM ""ITM1"" T1 WHERE T1.""ItemCode"" = T0.""ItemCode""" & _
                          " AND T1.""PriceList"" = " & base & "), 0)"
    End Select
End Function

' ==========================================
'  ANNULATION / CASCADE - utilitaires
' ==========================================
Private Function UndoPath() As String
    UndoPath = "U:\GromecOutlook\VentesPerte_annuler_" & Environ("USERNAME") & ".txt"
End Function

' Ecrit l'etat actuel d'une ligne ITM1 dans le fichier d'annulation
Private Sub SauverAncien(co As Object, fU As Object, art As String, liste As Long)
    Dim rs As Object
    Set rs = RunQuery(co, "SELECT ""BasePLNum"", ""Factor"", IFNULL(""Ovrwritten"", 'N') AS ""Ovr"", ""Price"" FROM ""ITM1""" & _
        " WHERE ""ItemCode"" = '" & Replace(art, "'", "''") & "' AND ""PriceList"" = " & liste)
    If RC(rs) > 0 Then
        fU.WriteLine art & vbTab & liste & vbTab & CLng(Num(GF(rs, "BasePLNum"))) & vbTab & _
            Trim(Str(Num(GF(rs, "Factor")))) & vbTab & Txt(GF(rs, "Ovr")) & vbTab & Trim(Str(Num(GF(rs, "Price"))))
    End If
End Sub

' Recalcule (en chaine) les listes dont "Lie a" = listeBase pour cet article.
' Les listes en prix manuel (Ovrwritten = Y) ne sont pas touchees (comptees dans mSkipManuel).
Private Function Cascade(co As Object, fU As Object, art As String, listeBase As Long) As Long
    Dim q(1 To 500) As Long, head As Long, tail As Long, vus As String
    Dim L As Long, rs As Object, n As Long, i As Long, deps() As Long, cnt As Long
    Dim a As String: a = Replace(art, "'", "''")
    head = 1: tail = 1: q(1) = listeBase: vus = "," & listeBase & ","
    Do While head <= tail
        L = q(head): head = head + 1
        Set rs = RunQuery(co, "SELECT COUNT(*) AS ""N"" FROM ""ITM1"" WHERE ""ItemCode"" = '" & a & "'" & _
            " AND ""BasePLNum"" = " & L & " AND ""PriceList"" <> " & L & " AND IFNULL(""Ovrwritten"", 'N') = 'Y'")
        mSkipManuel = mSkipManuel + CLng(Num(GF(rs, "N")))
        Set rs = RunQuery(co, "SELECT ""PriceList"" FROM ""ITM1"" WHERE ""ItemCode"" = '" & a & "'" & _
            " AND ""BasePLNum"" = " & L & " AND ""PriceList"" <> " & L & _
            " AND IFNULL(""Ovrwritten"", 'N') <> 'Y' AND ""Factor"" > 0 AND ""PriceList"" NOT IN (" & LISTES_PROTEGEES & ")")
        n = RC(rs)
        If n > 0 Then
            ReDim deps(1 To n)
            For i = 1 To n
                deps(i) = CLng(GF(rs, "PriceList"))
                MN rs
            Next i
            For i = 1 To n
                If InStr(vus, "," & deps(i) & ",") = 0 And tail < 500 Then
                    vus = vus & deps(i) & ","
                    SauverAncien co, fU, art, deps(i)
                    RunQuery co, "UPDATE ""ITM1"" AS T0 SET ""Price"" = ROUND(IFNULL((SELECT T1.""Price"" FROM ""ITM1"" T1" & _
                        " WHERE T1.""ItemCode"" = T0.""ItemCode"" AND T1.""PriceList"" = " & L & "), 0) * T0.""Factor"", 2)" & _
                        " WHERE T0.""ItemCode"" = '" & a & "' AND T0.""PriceList"" = " & deps(i)
                    WriteLog "CASCADE " & art & " liste " & deps(i) & " recalculee (base " & L & ")"
                    cnt = cnt + 1
                    tail = tail + 1: q(tail) = deps(i)
                End If
            Next i
        End If
    Loop
    Cascade = cnt
End Function

' ==========================================
'  ANNULER LA DERNIERE MODIFICATION (restaure les anciennes valeurs ITM1)
' ==========================================
Public Sub AnnulerDerniereModif()
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim p As String: p = UndoPath()
    If Not fso.FileExists(p) Then MsgBox "Aucune modification a annuler.", vbInformation: Exit Sub

    Dim f As Object, ligne As String, entete As String, lignes() As String, n As Long, feuille As String
    ReDim lignes(1 To 1)
    Set f = fso.OpenTextFile(p, 1)
    Do While Not f.AtEndOfStream
        ligne = f.ReadLine
        If Left(ligne, 1) = "#" Then
            entete = Mid(ligne, 3)
        ElseIf Left(ligne, 1) = "@" Then
            feuille = Mid(ligne, 2)
        ElseIf UBound(Split(ligne, vbTab)) = 5 Then
            n = n + 1
            ReDim Preserve lignes(1 To n)
            lignes(n) = ligne
        End If
    Loop
    f.Close
    If n = 0 Then MsgBox "Aucune modification a annuler.", vbInformation: Exit Sub

    If MsgBox("Restaurer " & n & " prix tels qu'avant la modification du " & entete & " ?", _
              vbYesNo + vbQuestion, "Annuler derniere modif") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub

    Dim i As Long, c() As String, ok As Long, ko As String, spTbl As String, spW As String
    ' Ordre inverse : la 1re valeur sauvegardee d'une ligne (l'originale) est appliquee en dernier
    For i = n To 1 Step -1
        c = Split(lignes(i), vbTab)
        Application.StatusBar = "Restauration " & (n - i + 1) & "/" & n
        On Error Resume Next
        If Left(c(0), 3) = "SP:" Then
            ' Prix special : SP:TABLE \t article \t client \t linenum \t (vide) \t prix
            spTbl = Mid(c(0), 4)
            spW = " WHERE ""ItemCode"" = '" & Replace(c(1), "'", "''") & "' AND ""CardCode"" = '" & Replace(c(2), "'", "''") & "'"
            If spTbl = "SPP1" And c(3) <> "" Then spW = spW & " AND ""LINENUM"" = " & CLng(Val(c(3)))
            If spTbl = "SPP2" And c(3) <> "" Then spW = spW & " AND ""SPP1LNum"" = " & CLng(Val(c(3))) & " AND ""Amount"" = " & Trim(Str(Val(c(4))))
            RunQuery co, "UPDATE """ & spTbl & """ SET ""Price"" = " & Trim(Str(Val(c(5)))) & spW
            If Err.Number <> 0 Then
                ko = ko & vbCrLf & c(1) & " " & spTbl & " " & c(2) & ": " & Err.Description
                Err.Clear
            Else
                ok = ok + 1
                WriteLog "ANNULE SP " & c(1) & " " & spTbl & " " & c(2) & " ln=" & c(3) & " prix=" & c(5)
            End If
        Else
            RunQuery co, "UPDATE ""ITM1"" SET ""BasePLNum"" = " & CLng(Val(c(2))) & ", ""Factor"" = " & Trim(Str(Val(c(3)))) & _
                ", ""Ovrwritten"" = '" & IIf(c(4) = "Y", "Y", "N") & "', ""Price"" = " & Trim(Str(Val(c(5)))) & _
                " WHERE ""ItemCode"" = '" & Replace(c(0), "'", "''") & "' AND ""PriceList"" = " & CLng(Val(c(1)))
            If Err.Number <> 0 Then
                ko = ko & vbCrLf & c(0) & " liste " & c(1) & ": " & Err.Description
                Err.Clear
            Else
                ok = ok + 1
                WriteLog "ANNULE " & c(0) & " liste " & c(1) & " -> lie=" & c(2) & " fac=" & c(3) & " net=" & c(4) & " prix=" & c(5)
            End If
        End If
        On Error GoTo 0
    Next i

    On Error Resume Next
    Set co = Nothing
    If fso.FileExists(p & ".annule") Then fso.DeleteFile p & ".annule"
    fso.MoveFile p, p & ".annule"
    On Error GoTo 0
    Application.StatusBar = False

    MsgBox ok & " prix restaures." & IIf(ko <> "", vbCrLf & vbCrLf & "Erreurs:" & ko, ""), _
        IIf(ko = "", vbInformation, vbExclamation), "Annuler derniere modif"

    ' Recharger l'onglet d'ou venait la modification
    If feuille = "" Then feuille = "Recherche article"
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(feuille)
    If feuille = "Prix incoherents" Then
        ChercherIncoherentsInterne True
    ElseIf feuille = "Ventes a perte" Then
        LancerAnalyse ws, False, True
    ElseIf Trim(CStr(ws.Range("B2").Value)) <> "" Then
        LancerAnalyse ws, True, True
    End If
End Sub
'@

try {
    $vbMod = $wb.VBProject.VBComponents.Add(1)
    $vbMod.Name = "ModVentesPerte"
    $vbMod.CodeModule.AddFromString($vbaCode)
    Write-Host "VBA injecte avec succes!"
    # Code de feuille "Recherche article" : surlignage jaune des cellules modifiees
    $sheetCode = @'
' Colonnes : F=6 Lie a, G=7 Facteur, H=8 Prix base, I=9 Prix vente, J=10 Profit %, K=11 % profit voulu (facteur),
'            S=19 Prix Net, T=20 % marge (prix net), U=21 Cout retenu
' Originaux caches : 41=F, 42=G, 43=S (prix net), 44=I (prix vente)
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim zone As Range, c As Range, r As Long
    ' No article (B2) + Entree -> lancer la recherche
    If Me.Name = "Recherche article" And Not Application.Intersect(Target, Me.Range("B2")) Is Nothing Then
        If Trim(CStr(Me.Range("B2").Value)) <> "" Then Application.Run "RechercherArticleSilencieux"
        Exit Sub
    End If
    ' Choix de la base de cout (I3) -> relancer la recherche
    If Me.Name = "Recherche article" And Not Application.Intersect(Target, Me.Range("I3")) Is Nothing Then
        If Trim(CStr(Me.Range("B2").Value)) <> "" Then Application.Run "RechercherArticleSilencieux"
        Exit Sub
    End If
    Dim cout As Double, base As Double, pctV As Double, pxV As Double, fac As Double
    On Error GoTo Fin
    Application.EnableEvents = False

    ' 1) K = % profit voulu -> Facteur (G), Prix vente (I), Profit % (J), Prix Net (S) = N
    Set zone = Application.Intersect(Target, Me.Range("K6:K100000"))
    If Not zone Is Nothing Then
        If zone.Cells.Count <= 5000 Then
            For Each c In zone.Cells
                r = c.Row
                If Trim(CStr(Me.Cells(r, 3).Value)) <> "" And IsNumeric(c.Value2) And Trim(CStr(c.Value2)) <> "" Then
                    If CStr(Me.Cells(r, 1).Value) <> "Liste de prix" Then
                        MsgBox "Ligne " & r & ": seulement pour les lignes 'Liste de prix'.", vbExclamation
                    Else
                        If UCase(Trim(CStr(Me.Cells(r, 19).Value2))) <> "N" Then Me.Cells(r, 19).Value = "N"
                        cout = CDbl(Me.Cells(r, 21).Value2)
                        base = 0
                        If IsNumeric(Me.Cells(r, 8).Value2) And Trim(CStr(Me.Cells(r, 8).Value2)) <> "" Then base = CDbl(Me.Cells(r, 8).Value2)
                        If base > 0 And CStr(Me.Cells(r, 6).Value2) = CStr(Me.Cells(r, 41).Value2) Then
                            fac = Round(cout * (1 + CDbl(c.Value2) / 100) / base, 2)
                            Me.Cells(r, 7).Value = fac
                            pxV = Round(base * fac, 2)
                            Me.Cells(r, 9).Value = pxV
                            If cout > 0 Then Me.Cells(r, 10).Value = (pxV - cout) / cout
                            HiliteCell r, 7: HiliteCell r, 9: HiliteCell r, 19
                        Else
                            Application.StatusBar = "Ligne " & r & ": facteur calcule a l'application (verifier 'Lie a' en F)."
                        End If
                    End If
                End If
            Next c
        End If
    End If

    ' 2) T = % marge -> Prix vente (I), Profit % (J), Prix Net (S) = Y
    Set zone = Application.Intersect(Target, Me.Range("T6:T100000"))
    If Not zone Is Nothing Then
        If zone.Cells.Count <= 5000 Then
            For Each c In zone.Cells
                r = c.Row
                If Trim(CStr(Me.Cells(r, 3).Value)) <> "" And IsNumeric(c.Value2) And Trim(CStr(c.Value2)) <> "" Then
                    pctV = CDbl(c.Value2)
                    If CStr(Me.Cells(r, 1).Value) <> "Liste de prix" Then
                        MsgBox "Ligne " & r & ": seulement pour les lignes 'Liste de prix'.", vbExclamation
                    ElseIf pctV >= 100 Or pctV < 0 Then
                        MsgBox "Ligne " & r & ": % marge doit etre entre 0 et 99.", vbExclamation
                    Else
                        cout = CDbl(Me.Cells(r, 21).Value2)
                        pxV = Round(cout / (1 - pctV / 100), 2)
                        Me.Cells(r, 9).Value = pxV
                        If cout > 0 Then Me.Cells(r, 10).Value = (pxV - cout) / cout
                        If UCase(Trim(CStr(Me.Cells(r, 19).Value2))) <> "Y" Then Me.Cells(r, 19).Value = "Y"
                        HiliteCell r, 9: HiliteCell r, 19
                    End If
                End If
            Next c
        End If
    End If

    ' 3) Facteur (G) -> Prix vente (I) = base x facteur, Profit % (J), Prix Net (S) = N si etait Y
    Set zone = Application.Intersect(Target, Me.Range("G6:G100000"))
    If Not zone Is Nothing Then
        If zone.Cells.Count <= 5000 Then
            For Each c In zone.Cells
                r = c.Row
                If Trim(CStr(Me.Cells(r, 3).Value)) <> "" And CStr(Me.Cells(r, 1).Value) = "Liste de prix" _
                   And IsNumeric(c.Value2) And Trim(CStr(c.Value2)) <> "" Then
                    fac = CDbl(c.Value2)
                    If fac > 0 Then
                        If UCase(Trim(CStr(Me.Cells(r, 19).Value2))) = "Y" Then Me.Cells(r, 19).Value = "N"
                        base = 0
                        If IsNumeric(Me.Cells(r, 8).Value2) And Trim(CStr(Me.Cells(r, 8).Value2)) <> "" Then base = CDbl(Me.Cells(r, 8).Value2)
                        If base > 0 Then
                            pxV = Round(base * fac, 2)
                            Me.Cells(r, 9).Value = pxV
                            cout = 0
                            If IsNumeric(Me.Cells(r, 21).Value2) And Trim(CStr(Me.Cells(r, 21).Value2)) <> "" Then cout = CDbl(Me.Cells(r, 21).Value2)
                            If cout > 0 Then Me.Cells(r, 10).Value = (pxV - cout) / cout
                            HiliteCell r, 9: HiliteCell r, 19
                        End If
                    End If
                End If
            Next c
        End If
    End If

    ' 4) Prix vente (I) -> Facteur (G) = prix / base (si Liste de prix et pas net), Profit % (J) toujours
    Set zone = Application.Intersect(Target, Me.Range("I6:I100000"))
    If Not zone Is Nothing Then
        If zone.Cells.Count <= 5000 Then
            For Each c In zone.Cells
                r = c.Row
                If Trim(CStr(Me.Cells(r, 3).Value)) <> "" And IsNumeric(c.Value2) And Trim(CStr(c.Value2)) <> "" Then
                    pxV = CDbl(c.Value2)
                    If CStr(Me.Cells(r, 1).Value) = "Liste de prix" Then
                        base = 0
                        If IsNumeric(Me.Cells(r, 8).Value2) And Trim(CStr(Me.Cells(r, 8).Value2)) <> "" Then base = CDbl(Me.Cells(r, 8).Value2)
                        If base > 0 And UCase(Trim(CStr(Me.Cells(r, 19).Value2))) <> "Y" Then
                            Me.Cells(r, 7).Value = Round(pxV / base, 4)
                            HiliteCell r, 7
                        End If
                    End If
                    cout = 0
                    If IsNumeric(Me.Cells(r, 21).Value2) And Trim(CStr(Me.Cells(r, 21).Value2)) <> "" Then cout = CDbl(Me.Cells(r, 21).Value2)
                    If cout > 0 Then Me.Cells(r, 10).Value = (pxV - cout) / cout
                End If
            Next c
        End If
    End If

    ' 5) Surligne en jaune F-G-I-S modifiees
    Set zone = Application.Intersect(Target, Me.Range("F6:G100000,I6:I100000,S6:S100000"))
    If Not zone Is Nothing Then
        If zone.Cells.Count <= 5000 Then
            Dim col As Long, a As Variant, o As Variant, dif As Boolean
            For Each c In zone.Cells
                r = c.Row
                If Trim(CStr(Me.Cells(r, 3).Value)) <> "" Then
                    Select Case c.Column
                        Case 6: col = 41
                        Case 7: col = 42
                        Case 19: col = 43
                        Case Else: col = 44
                    End Select
                    a = c.Value2: o = Me.Cells(r, col).Value2
                    If IsNumeric(a) And IsNumeric(o) And Trim(CStr(a)) <> "" And Trim(CStr(o)) <> "" Then
                        dif = Abs(CDbl(a) - CDbl(o)) > 0.000001
                    Else
                        dif = UCase(Trim(CStr(a))) <> UCase(Trim(CStr(o)))
                    End If
                    If dif Then
                        c.Interior.Color = RGB(255, 255, 0)
                    ElseIf Me.Cells(r, 1).Interior.ColorIndex = xlNone Then
                        c.Interior.ColorIndex = xlNone
                    Else
                        c.Interior.Color = Me.Cells(r, 1).Interior.Color
                    End If
                End If
            Next c
        End If
    End If
Fin:
    Application.EnableEvents = True
End Sub

Private Sub HiliteCell(ByVal r As Long, ByVal cl As Long)
    Dim col As Long, a As Variant, o As Variant, dif As Boolean
    Select Case cl
        Case 6: col = 41
        Case 7: col = 42
        Case 19: col = 43
        Case 9: col = 44
        Case Else: Exit Sub
    End Select
    a = Me.Cells(r, cl).Value2: o = Me.Cells(r, col).Value2
    If IsNumeric(a) And IsNumeric(o) And Trim(CStr(a)) <> "" And Trim(CStr(o)) <> "" Then
        dif = Abs(CDbl(a) - CDbl(o)) > 0.000001
    Else
        dif = UCase(Trim(CStr(a))) <> UCase(Trim(CStr(o)))
    End If
    If dif Then
        Me.Cells(r, cl).Interior.Color = RGB(255, 255, 0)
    ElseIf Me.Cells(r, 1).Interior.ColorIndex = xlNone Then
        Me.Cells(r, cl).Interior.ColorIndex = xlNone
    Else
        Me.Cells(r, cl).Interior.Color = Me.Cells(r, 1).Interior.Color
    End If
End Sub
'@
    foreach ($c in $wb.VBProject.VBComponents) {
        if ($c.Type -eq 100) {
            $nm = ""
            try { $nm = $c.Properties.Item("Name").Value } catch {}
            if ($nm -eq "Recherche article" -or $nm -eq "Ventes a perte") { $c.CodeModule.AddFromString($sheetCode) }
            if ($nm -eq "ThisWorkbook" -or $c.Name -eq "ThisWorkbook") {
                $c.CodeModule.AddFromString(@'
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    DeconnecterSAPCache
End Sub
'@)
            }
        }
    }
} catch {
    Write-Host "ERREUR injection VBA: $($_.Exception.Message)"
    Write-Host "Verifiez que 'Acces approuve au modele objet VBA' est active dans Excel."
    exit 1
}

$wb.SaveAs($xlsmPath, 52)
Write-Host "Fichier sauvegarde: $xlsmPath"
Write-Host ""
Write-Host "====================================="
Write-Host "  VentesPerte.xlsm cree et ouvert!"
Write-Host "  Boutons (ou Alt+F8):"
Write-Host "    - ChargerGroupesEtListes : Charge groupes + listes de SAP"
Write-Host "    - AnalyserVentesPerte    : Trouve prix vente < cout moyen"
Write-Host "    - RechercherArticle      : Meme analyse pour un/des articles"
Write-Host "    - AppliquerModifsArticle : Ecrit F-G-I-S dans SAP + prix des listes liees"
Write-Host "    - AppliquerModifsVentesPerte : Ecrit F-G-I-S dans SAP + prix des listes liees"
Write-Host "    - AnnulerDerniereModif   : Restaure les prix d'avant la derniere modif"
Write-Host "    - ChercherIncoherents / CorrigerTousIncoherents : onglet Prix incoherents"
Write-Host "====================================="
