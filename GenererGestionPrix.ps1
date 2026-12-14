<#
  GenererGestionPrix.ps1 - Genere GestionPrix.xlsm
  Scenario 1: Appliquer facteurs par groupe de produits sur listes de prix clients
  MODE TABLEAU: saisie libre Code Grp / Liste cible / Liste base / Facteur
  Le nom du groupe se remplit automatiquement (VLOOKUP sur onglet Groupes)
#>

$xlsmPath = "U:\GromecOutlook\GestionPrix.xlsm"

# Fermer Excel s'il a le fichier ouvert
$procs = Get-Process Excel -ErrorAction SilentlyContinue
if ($procs -and (Test-Path $xlsmPath)) {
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

function Set-Headers($ws, [int]$row, [int]$startCol, [string[]]$headers, [long]$bgColor, [long]$fgColor) {
    $endCol = $startCol + $headers.Count - 1
    $startCell = $ws.Cells($row, $startCol)
    $endCell = $ws.Cells($row, $endCol)
    $rng = $ws.Range($startCell, $endCell)
    $rng.Value2 = $headers
    $rng.Font.Bold = $true
    $rng.Interior.Color = $bgColor
    $rng.Font.Color = $fgColor
}

$wb = $xl.Workbooks.Add()

while ($wb.Sheets.Count -gt 1) { $wb.Sheets($wb.Sheets.Count).Delete() }

# -- Feuilles --
$wsFact = $wb.Sheets(1)
$wsFact.Name = "Facteurs"
$wsGroupes = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsFact)
$wsGroupes.Name = "Groupes"
$wsListes = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsGroupes)
$wsListes.Name = "Listes"
$wsPrixNet = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsFact)
$wsPrixNet.Name = "Prix Net"
$wsFini = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsPrixNet)
$wsFini.Name = "Import Finition"
$wsSP = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsFini)
$wsSP.Name = "Prix Speciaux"
$wsRQ = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsSP)
$wsRQ.Name = "Remise Qte"

# ===== ONGLET FACTEURS =====
$wsFact.Cells(1,1).Value2 = "GESTION DES PRIX - FACTEURS PAR GROUPE"
$wsFact.Cells(1,1).Font.Bold = $true
$wsFact.Cells(1,1).Font.Size = 14

$wsFact.Cells(3,1).Value2 = "Inscrivez vos operations ci-dessous. Le nom du groupe se remplit automatiquement."
$wsFact.Cells(3,1).Font.Color = 0x808080
$wsFact.Cells(3,1).Font.Italic = $true

# Headers row 5
$hdrF = @("Code Famille","Nom du groupe","Liste cible","Liste base","Facteur")
Set-Headers $wsFact 5 1 $hdrF 0x8B4513 0xFFFFFF
$wsFact.Columns("A:A").ColumnWidth = 12
$wsFact.Columns("B:B").ColumnWidth = 38
$wsFact.Columns("C:C").ColumnWidth = 14
$wsFact.Columns("D:D").ColumnWidth = 14
$wsFact.Columns("E:E").ColumnWidth = 12

# Pre-fill 500 input rows with alternating colors and VLOOKUP formula
$wsFact.Range("A6:E505").Interior.Color = 0xE0FFFF
$wsFact.Range("B6:B505").Font.Color = 0x404040
for ($r = 6; $r -le 505; $r++) {
    $wsFact.Cells($r, 2).Formula = "=IF(A$r="""","""",IFERROR(VLOOKUP(A$r,Groupes!A:B,2,FALSE),""Groupe inconnu""))"
}
for ($r = 7; $r -le 505; $r += 2) {
    $wsFact.Range("A${r}:E${r}").Interior.Color = 0xFFF8F0
}

# Reference listes de prix (colonnes G-J)
$hdrRef = @("#","Nom de la liste","Base #","Facteur SAP")
Set-Headers $wsFact 5 7 $hdrRef 0x003366 0xFFFFFF
$wsFact.Columns("G:G").ColumnWidth = 6
$wsFact.Columns("H:H").ColumnWidth = 30
$wsFact.Columns("I:I").ColumnWidth = 8
$wsFact.Columns("J:J").ColumnWidth = 12

# Separator column F
$wsFact.Columns("F:F").ColumnWidth = 3

# Boutons Facteurs (AddFormControl compatible Win build 17763)
$xlButtonControl = 0
$btn = $wsFact.Shapes.AddFormControl($xlButtonControl, 400, 5, 180, 25)
$btn.TextFrame.Characters().Text = "Charger Groupes et Listes"
$btn.OnAction = "ChargerGroupesEtListes"

$btn2 = $wsFact.Shapes.AddFormControl($xlButtonControl, 400, 35, 180, 25)
$btn2.TextFrame.Characters().Text = "Appliquer Facteurs"
$btn2.OnAction = "AppliquerFacteurs"

$btn3 = $wsFact.Shapes.AddFormControl($xlButtonControl, 600, 5, 140, 25)
$btn3.TextFrame.Characters().Text = "Tout Effacer"
$btn3.OnAction = "ToutEffacer"

# ===== ONGLET PRIX NET =====
$wsPrixNet.Cells(1,1).Value2 = "PRIX NET - LISTES CLIENTS DEDIEES"
$wsPrixNet.Cells(1,1).Font.Bold = $true
$wsPrixNet.Cells(1,1).Font.Size = 14

$wsPrixNet.Cells(3,1).Value2 = "Inscrivez le code article Gromec et le prix net. Le prix sera mis en mode Manuel dans SAP."
$wsPrixNet.Cells(3,1).Font.Color = 0x808080
$wsPrixNet.Cells(3,1).Font.Italic = $true

$hdrPN = @("Code Article","Prix net","Liste de prix")
Set-Headers $wsPrixNet 5 1 $hdrPN 0x006400 0xFFFFFF
$wsPrixNet.Columns("A:A").ColumnWidth = 20
$wsPrixNet.Columns("B:B").ColumnWidth = 14
$wsPrixNet.Columns("C:C").ColumnWidth = 14

$wsPrixNet.Range("A6:C505").Interior.Color = 0xE0FFFF
$wsPrixNet.Range("B6:B505").NumberFormat = "0.00"
for ($r = 7; $r -le 505; $r += 2) {
    $wsPrixNet.Range("A${r}:C${r}").Interior.Color = 0xFFF8F0
}

# Reference listes sur Prix Net (E-H, avec D comme spacer)
$hdrRefPN = @("#","Nom de la liste","Base #","Facteur SAP")
Set-Headers $wsPrixNet 5 5 $hdrRefPN 0x003366 0xFFFFFF
$wsPrixNet.Columns("D:D").ColumnWidth = 3
$wsPrixNet.Columns("E:E").ColumnWidth = 6
$wsPrixNet.Columns("F:F").ColumnWidth = 30
$wsPrixNet.Columns("G:G").ColumnWidth = 8
$wsPrixNet.Columns("H:H").ColumnWidth = 12

# Bouton Prix Net
$btnPN = $wsPrixNet.Shapes.AddFormControl($xlButtonControl, 400, 5, 180, 25)
$btnPN.TextFrame.Characters().Text = "Appliquer Prix Net"
$btnPN.OnAction = "AppliquerPrixNet"

# ===== ONGLET IMPORT FINITION =====
$wsFini.Cells(1,1).Value2 = "IMPORT FINITION - Prix net + Facteurs par liste"
$wsFini.Cells(1,1).Font.Bold = $true
$wsFini.Cells(1,1).Font.Size = 14

$wsFini.Cells(3,1).Value2 = "Config"
$wsFini.Cells(3,1).Font.Bold = $true
$wsFini.Cells(3,1).Font.Color = 0x808080

$wsFini.Cells(4,1).Value2 = "Liste:"
$wsFini.Cells(4,1).Font.Bold = $true
$wsFini.Cells(5,1).Value2 = "Base:"
$wsFini.Cells(5,1).Font.Bold = $true

$defaultListes = @("1", "2", "10", "64", "4", "9", "17", "", "", "", "")
$defaultBases  = @("0", "0",  "2",  "2", "2", "2",  "2", "2", "2", "2", "2")
# Row 4: listes (B4:L4)
$rngL = $wsFini.Range("B4:L4")
$rngL.Value2 = $defaultListes
$rngL.Interior.Color = 0xE0FFFF
$rngL.Font.Bold = $true
$rngL.HorizontalAlignment = -4108
# Row 5: bases (B5:L5)
$basesRow = @("Prix net","Prix net","2","2","2","2","2","2","2","2","2")
$rngB = $wsFini.Range("B5:L5")
$rngB.Value2 = $basesRow
$rngB.HorizontalAlignment = -4108
$wsFini.Range("B5:C5").Font.Italic = $true
$wsFini.Range("D5:L5").Interior.Color = 0xE0FFFF

# Headers row 7 (A7:L7)
$hdrFini7 = @("Code Article","Prix net","Prix net","Facteur","Facteur","Facteur","Facteur","Facteur","Facteur","Facteur","Facteur","Facteur")
$rng7 = $wsFini.Range("A7:L7")
$rng7.Value2 = $hdrFini7
$rng7.Font.Bold = $true
$rng7.Interior.Color = 0x800080
$rng7.Font.Color = 0xFFFFFF
$wsFini.Range("B7:L7").HorizontalAlignment = -4108

$wsFini.Columns("A:A").ColumnWidth = 18
$wsFini.Range("B:L").ColumnWidth = 12

# 2000 input rows (8-2007) with alternating colors — 12 columns (A-L)
$wsFini.Range("A8:L2007").Interior.Color = 0xE0FFFF
for ($r = 9; $r -le 2007; $r += 2) {
    $wsFini.Range("A${r}:L${r}").Interior.Color = 0xFFF8F0
}

# Reference listes (N-Q, avec M comme spacer)
$hdrRefFini = @("#","Nom de la liste","Base #","Facteur SAP")
Set-Headers $wsFini 7 14 $hdrRefFini 0x003366 0xFFFFFF
$wsFini.Columns("M:M").ColumnWidth = 3
$wsFini.Columns("N:N").ColumnWidth = 6
$wsFini.Columns("O:O").ColumnWidth = 30
$wsFini.Columns("P:P").ColumnWidth = 8
$wsFini.Columns("Q:Q").ColumnWidth = 12

# Bouton Import Finition
$btnFI = $wsFini.Shapes.AddFormControl($xlButtonControl, 400, 5, 180, 25)
$btnFI.TextFrame.Characters().Text = "Appliquer Import Finition"
$btnFI.OnAction = "AppliquerImportFinition"

# ===== ONGLET PRIX SPECIAUX =====
$wsSP.Cells(1,1).Value2 = "PRIX SPECIAUX PAR PARTENAIRE"
$wsSP.Cells(1,1).Font.Bold = $true
$wsSP.Cells(1,1).Font.Size = 14

$wsSP.Cells(3,1).Value2 = "Inscrivez le code client, article, prix, dates et liste. Import dans OSPP + SPP1."
$wsSP.Cells(3,1).Font.Color = 0x808080
$wsSP.Cells(3,1).Font.Italic = $true

$hdrSP = @("Code Client","Code Article","Prix","Devise","Date debut","Date fin","Liste")
Set-Headers $wsSP 5 1 $hdrSP 0xCC3300 0xFFFFFF
$wsSP.Columns("A:A").ColumnWidth = 16
$wsSP.Columns("B:B").ColumnWidth = 18
$wsSP.Columns("C:C").ColumnWidth = 14
$wsSP.Columns("D:D").ColumnWidth = 10
$wsSP.Columns("E:E").ColumnWidth = 14
$wsSP.Columns("F:F").ColumnWidth = 14
$wsSP.Columns("G:G").ColumnWidth = 10

$wsSP.Cells(4,4).Value2 = "$ par defaut"
$wsSP.Cells(4,4).Font.Color = 0x808080
$wsSP.Cells(4,4).Font.Italic = $true
$wsSP.Cells(4,4).Font.Size = 9
$wsSP.Cells(4,7).Value2 = "4 par defaut"
$wsSP.Cells(4,7).Font.Color = 0x808080
$wsSP.Cells(4,7).Font.Italic = $true
$wsSP.Cells(4,7).Font.Size = 9

$wsSP.Range("A6:G505").Interior.Color = 0xE0FFFF
$wsSP.Range("C6:C505").NumberFormat = "0.00"
$wsSP.Range("E6:E505").NumberFormat = "@"
$wsSP.Range("F6:F505").NumberFormat = "@"
for ($r = 7; $r -le 505; $r += 2) {
    $wsSP.Range("A${r}:G${r}").Interior.Color = 0xFFF8F0
}

$hdrRefSP = @("#","Nom de la liste","Base #","Facteur SAP")
Set-Headers $wsSP 5 9 $hdrRefSP 0x003366 0xFFFFFF
$wsSP.Columns("H:H").ColumnWidth = 3
$wsSP.Columns("I:I").ColumnWidth = 6
$wsSP.Columns("J:J").ColumnWidth = 30
$wsSP.Columns("K:K").ColumnWidth = 8
$wsSP.Columns("L:L").ColumnWidth = 12

# Bouton Prix Speciaux
$btnSP = $wsSP.Shapes.AddFormControl($xlButtonControl, 400, 5, 180, 25)
$btnSP.TextFrame.Characters().Text = "Appliquer Prix Speciaux"
$btnSP.OnAction = "AppliquerPrixSpeciaux"

# ===== ONGLET REMISE QTE =====
$wsRQ.Cells(1,1).Value2 = "REMISE PAR QUANTITE ET PERIODE"
$wsRQ.Cells(1,1).Font.Bold = $true
$wsRQ.Cells(1,1).Font.Size = 14

$wsRQ.Cells(3,1).Value2 = "Inscrivez code article, prix, dates (format 20261208) et liste de prix. Import dans OSPP + SPP1 (CardCode = *Liste)."
$wsRQ.Cells(3,1).Font.Color = 0x808080
$wsRQ.Cells(3,1).Font.Italic = $true

$hdrRQ = @("Code Article","Prix","Devise","Date debut","Date fin","Liste")
Set-Headers $wsRQ 5 1 $hdrRQ 0x006633 0xFFFFFF
$wsRQ.Columns("A:A").ColumnWidth = 18
$wsRQ.Columns("B:B").ColumnWidth = 14
$wsRQ.Columns("C:C").ColumnWidth = 10
$wsRQ.Columns("D:D").ColumnWidth = 20
$wsRQ.Columns("E:E").ColumnWidth = 20
$wsRQ.Columns("F:F").ColumnWidth = 10

$wsRQ.Cells(4,3).Value2 = "$ par defaut"
$wsRQ.Cells(4,3).Font.Color = 0x808080
$wsRQ.Cells(4,3).Font.Italic = $true
$wsRQ.Cells(4,3).Font.Size = 9
$wsRQ.Cells(4,6).Value2 = "4 par defaut"
$wsRQ.Cells(4,6).Font.Color = 0x808080
$wsRQ.Cells(4,6).Font.Italic = $true
$wsRQ.Cells(4,6).Font.Size = 9

$wsRQ.Range("A6:F505").Interior.Color = 0xE0FFE0
$wsRQ.Range("B6:B505").NumberFormat = "0.0000"
$wsRQ.Range("D6:D505").NumberFormat = "@"
$wsRQ.Range("E6:E505").NumberFormat = "@"
for ($r = 7; $r -le 505; $r += 2) {
    $wsRQ.Range("A${r}:F${r}").Interior.Color = 0xF0FFF0
}

# Bouton Remise Qte
$btnRQ = $wsRQ.Shapes.AddFormControl($xlButtonControl, 400, 5, 180, 25)
$btnRQ.TextFrame.Characters().Text = "Appliquer Remise Qte"
$btnRQ.OnAction = "AppliquerRemiseQte"

# ===== ONGLET GROUPES =====
$hdrG = @("Code Famille","Nom du groupe","Code SAP","Nb articles")
Set-Headers $wsGroupes 1 1 $hdrG 0x8B4513 0xFFFFFF
$wsGroupes.Columns("A:A").ColumnWidth = 12
$wsGroupes.Columns("B:B").ColumnWidth = 35
$wsGroupes.Columns("C:C").ColumnWidth = 10
$wsGroupes.Columns("D:D").ColumnWidth = 12

# ===== ONGLET LISTES =====
$hdrL = @("#","Nom de la liste","Base #","Facteur")
Set-Headers $wsListes 1 1 $hdrL 0x003366 0xFFFFFF
$wsListes.Columns("A:A").ColumnWidth = 6
$wsListes.Columns("B:B").ColumnWidth = 35
$wsListes.Columns("C:C").ColumnWidth = 8
$wsListes.Columns("D:D").ColumnWidth = 10

$wsFact.Activate()
$wsFact.Cells(6,1).Select()

# ========== INJECTION VBA ==========
Write-Host "Injection du code VBA..."

$vbaCode = @'
Option Explicit

Private mSapUser As String
Private mSapPass As String
Private Const LOG_PATH As String = "U:\GromecOutlook\GestionPrix.log"

Private Sub WriteLog(msg As String)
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
    Dim company As Object
    Set company = CreateObject("SAPbobsCOM.Company")

    If mSapUser = "" Or mSapPass = "" Then
        If Not GetSAPLogin() Then
            Set ConnectSAP = Nothing: Exit Function
        End If
    End If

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
    Set ConnectSAP = company
End Function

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

Private Function RC(rs As Object) As Long
    RC = CLng(CallByName(rs, "RecordCount", VbGet))
End Function

Private Sub MN(rs As Object)
    CallByName rs, "MoveNext", VbMethod
End Sub

' ==========================================
'  CHARGER DONNEES SAP (groupes + listes)
' ==========================================
Public Sub ChargerGroupesEtListes()
    Application.StatusBar = "Connexion SAP..."
    Application.ScreenUpdating = False
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Application.ScreenUpdating = True: Exit Sub

    On Error GoTo ErrCGL

    Dim wsF As Worksheet: Set wsF = ThisWorkbook.Sheets("Facteurs")
    Dim wsG As Worksheet: Set wsG = ThisWorkbook.Sheets("Groupes")
    Dim wsL As Worksheet: Set wsL = ThisWorkbook.Sheets("Listes")
    Dim wsFI As Worksheet: Set wsFI = ThisWorkbook.Sheets("Import Finition")
    Dim wsPN As Worksheet: Set wsPN = ThisWorkbook.Sheets("Prix Net")
    Dim wsSP As Worksheet: Set wsSP = ThisWorkbook.Sheets("Prix Speciaux")

    ' --- Charger groupes ---
    Dim lr As Long
    lr = wsG.Cells(wsG.Rows.Count, 1).End(xlUp).Row
    If lr > 1 Then wsG.Range(wsG.Cells(2, 1), wsG.Cells(lr, 4)).ClearContents

    Application.StatusBar = "Chargement groupes de produits..."
    Dim rsG As Object
    Set rsG = RunQuery(co, "SELECT g.""ItmsGrpCod"", g.""ItmsGrpNam"", COUNT(i.""ItemCode"") AS ""NbItems"" FROM ""OITB"" g LEFT JOIN ""OITM"" i ON g.""ItmsGrpCod"" = i.""ItmsGrpCod"" GROUP BY g.""ItmsGrpCod"", g.""ItmsGrpNam"" ORDER BY g.""ItmsGrpCod""")
    Dim cntG As Long: cntG = RC(rsG)
    Dim r As Long
    For r = 1 To cntG
        Dim grpNam As String: grpNam = CStr(GF(rsG, "ItmsGrpNam"))
        Dim codeFam As String: codeFam = ""
        Dim nomGrp As String: nomGrp = grpNam
        Dim dashPos As Long: dashPos = InStr(grpNam, "-")
        If dashPos > 1 Then
            codeFam = Trim(Left(grpNam, dashPos - 1))
            nomGrp = Trim(Mid(grpNam, dashPos + 1))
        End If
        wsG.Cells(1 + r, 1).Value = codeFam
        wsG.Cells(1 + r, 2).Value = nomGrp
        wsG.Cells(1 + r, 3).Value = GF(rsG, "ItmsGrpCod")
        wsG.Cells(1 + r, 4).Value = GF(rsG, "NbItems")
        MN rsG
    Next r

    ' --- Charger listes de prix ---
    Application.StatusBar = "Chargement listes de prix..."
    lr = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
    If lr > 1 Then wsL.Range(wsL.Cells(2, 1), wsL.Cells(lr, 4)).ClearContents

    ' Reference sur Facteurs (G-J)
    lr = wsF.Cells(wsF.Rows.Count, 7).End(xlUp).Row
    If lr > 5 Then wsF.Range(wsF.Cells(6, 7), wsF.Cells(lr, 10)).ClearContents

    Dim rsL As Object
    Set rsL = RunQuery(co, "SELECT ""ListNum"",""ListName"",""BASE_NUM"",""Factor"" FROM ""OPLN"" ORDER BY ""ListNum""")
    Dim cntL As Long: cntL = RC(rsL)
    For r = 1 To cntL
        wsL.Cells(1 + r, 1).Value = GF(rsL, "ListNum")
        wsL.Cells(1 + r, 2).Value = GF(rsL, "ListName")
        wsL.Cells(1 + r, 3).Value = GF(rsL, "BASE_NUM")
        wsL.Cells(1 + r, 4).Value = GF(rsL, "Factor")
        wsF.Cells(5 + r, 7).Value = GF(rsL, "ListNum")
        wsF.Cells(5 + r, 8).Value = GF(rsL, "ListName")
        wsF.Cells(5 + r, 9).Value = GF(rsL, "BASE_NUM")
        wsF.Cells(5 + r, 10).Value = GF(rsL, "Factor")
        wsFI.Cells(7 + r, 14).Value = GF(rsL, "ListNum")
        wsFI.Cells(7 + r, 15).Value = GF(rsL, "ListName")
        wsFI.Cells(7 + r, 16).Value = GF(rsL, "BASE_NUM")
        wsFI.Cells(7 + r, 17).Value = GF(rsL, "Factor")
        wsPN.Cells(5 + r, 5).Value = GF(rsL, "ListNum")
        wsPN.Cells(5 + r, 6).Value = GF(rsL, "ListName")
        wsPN.Cells(5 + r, 7).Value = GF(rsL, "BASE_NUM")
        wsPN.Cells(5 + r, 8).Value = GF(rsL, "Factor")
        wsSP.Cells(5 + r, 9).Value = GF(rsL, "ListNum")
        wsSP.Cells(5 + r, 10).Value = GF(rsL, "ListName")
        wsSP.Cells(5 + r, 11).Value = GF(rsL, "BASE_NUM")
        wsSP.Cells(5 + r, 12).Value = GF(rsL, "Factor")
        MN rsL
    Next r

    Application.StatusBar = cntG & " groupes, " & cntL & " listes chargees"
    GoTo CleanCGL
ErrCGL:
    MsgBox "Erreur: " & Err.Description, vbCritical
CleanCGL:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

Public Sub ChargerGroupes()
    Call ChargerGroupesEtListes
End Sub

Public Sub ChargerListes()
    Call ChargerGroupesEtListes
End Sub

' ==========================================
'  APPLIQUER FACTEURS - Tableau simple
' ==========================================
Public Sub AppliquerFacteurs()
    Dim wsF As Worksheet: Set wsF = ThisWorkbook.Sheets("Facteurs")
    Dim wsG As Worksheet: Set wsG = ThisWorkbook.Sheets("Groupes")

    Dim ops() As String
    Dim nbOps As Long: nbOps = 0
    Dim r As Long

    r = 6
    Do While r <= 505
        Dim codeFamille As Variant: codeFamille = wsF.Cells(r, 1).Value
        Dim listeCible As Variant: listeCible = wsF.Cells(r, 3).Value
        Dim listeBase As Variant: listeBase = wsF.Cells(r, 4).Value
        Dim facteur As Variant: facteur = wsF.Cells(r, 5).Value

        If codeFamille <> "" And listeCible <> "" And facteur <> "" Then
            If listeBase = "" Then listeBase = 1
            ' Chercher le code SAP correspondant au code famille
            Dim sapCode As String: sapCode = ""
            Dim rg As Long
            Dim lastG As Long: lastG = wsG.Cells(wsG.Rows.Count, 1).End(xlUp).Row
            For rg = 2 To lastG
                If CStr(wsG.Cells(rg, 1).Value) = CStr(codeFamille) Then
                    sapCode = CStr(wsG.Cells(rg, 3).Value)
                    Exit For
                End If
            Next rg
            If sapCode = "" Then
                MsgBox "Code famille " & codeFamille & " introuvable dans l'onglet Groupes (ligne " & r & ")." & vbCrLf & _
                       "Avez-vous charge les groupes?", vbExclamation
                Exit Sub
            End If
            nbOps = nbOps + 1
            ReDim Preserve ops(1 To 5, 1 To nbOps)
            ops(1, nbOps) = CStr(codeFamille)
            ops(2, nbOps) = CStr(listeCible)
            ops(3, nbOps) = CStr(facteur)
            ops(4, nbOps) = CStr(listeBase)
            ops(5, nbOps) = sapCode
        End If
        r = r + 1
    Loop

    If nbOps = 0 Then
        MsgBox "Aucune operation saisie." & vbCrLf & vbCrLf & _
               "Remplissez les colonnes:" & vbCrLf & _
               "A = Code Famille, C = Liste cible, D = Liste base, E = Facteur", vbExclamation
        Exit Sub
    End If

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Exit Sub

    On Error GoTo ErrApp

    Dim msg As String, g As Long
    msg = "RESUME - " & nbOps & " operations:" & vbCrLf & vbCrLf
    For g = 1 To nbOps
        Dim grpNom As String: grpNom = CStr(wsF.Cells(5 + g, 2).Value)
        If Len(grpNom) > 20 Then grpNom = Left(grpNom, 20) & "..."
        msg = msg & "Fam " & ops(1, g) & " (" & grpNom & ") -> Liste " & ops(2, g) & " (base " & ops(4, g) & ") x" & ops(3, g) & vbCrLf
        If g >= 20 And nbOps > 20 Then
            msg = msg & "... et " & (nbOps - 20) & " autres" & vbCrLf
            Exit For
        End If
    Next g
    msg = msg & vbCrLf & "CONFIRMER l'application?"

    If MsgBox(msg, vbYesNo + vbQuestion, "Confirmer") <> vbYes Then
        GoTo CleanApp
    End If

    Dim cntOK As Long: cntOK = 0
    Dim errList As String: errList = ""
    Dim totalDone As Long: totalDone = 0

    For g = 1 To nbOps
        Application.StatusBar = "Operation " & g & "/" & nbOps & " - Chargement articles famille " & ops(1, g) & "..."
        Dim sql As String
        sql = "SELECT ""ItemCode"" FROM ""OITM"" WHERE ""ItmsGrpCod"" = " & ops(5, g) & _
              " AND LEFT(""ItemCode"",2) NOT IN ('PT','PR','TA','TB','TC','TD')"
        Dim rsQ As Object: Set rsQ = co.GetBusinessObject(300)
        CallByName rsQ, "DoQuery", VbMethod, sql

        Dim artCodes() As String, nbArt As Long: nbArt = 0
        Do While CLng(CallByName(rsQ, "EoF", VbGet)) = 0
            nbArt = nbArt + 1
            ReDim Preserve artCodes(1 To nbArt)
            Dim flds As Object: Set flds = CallByName(rsQ, "Fields", VbGet)
            Dim fld0 As Object: Set fld0 = CallByName(flds, "Item", VbGet, CLng(0))
            artCodes(nbArt) = CStr(CallByName(fld0, "Value", VbGet))
            Set fld0 = Nothing: Set flds = Nothing
            CallByName rsQ, "MoveNext", VbMethod
        Loop
        Set rsQ = Nothing

        Dim targetList As Long: targetList = CLng(ops(2, g))
        Dim baseList As Long: baseList = CLng(ops(4, g))
        Dim factVal As Double: factVal = CDbl(Replace(ops(3, g), ",", "."))
        Dim fStr As String: fStr = Trim(Str(factVal))

        Dim a As Long, lot As String, nb As Long
        Dim rsU As Object: Set rsU = co.GetBusinessObject(300)
        lot = "": nb = 0
        For a = 1 To nbArt
            totalDone = totalDone + 1
            If lot <> "" Then lot = lot & ","
            lot = lot & "'" & Replace(artCodes(a), "'", "''") & "'"
            nb = nb + 1
            If nb = 200 Or a = nbArt Then
                Application.StatusBar = "Facteurs SQL - Fam " & ops(1, g) & " (" & a & "/" & nbArt & ")"
                sql = "UPDATE ""ITM1"" SET ""BasePLNum"" = " & baseList & ", ""Factor"" = " & fStr & _
                      ", ""Price"" = ROUND((SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = ""ITM1"".""ItemCode"" AND pb.""PriceList"" = " & baseList & ") * " & fStr & ", 2)" & _
                      " WHERE ""PriceList"" = " & targetList & " AND ""ItemCode"" IN (" & lot & ")"
                On Error Resume Next
                CallByName rsU, "DoQuery", VbMethod, sql
                If Err.Number <> 0 Then
                    WriteLog "FACTEUR ERR SQL: Fam " & ops(1, g) & " lot " & a & ": " & Err.Description
                    errList = errList & "Fam " & ops(1, g) & " lot " & a & ": " & Err.Description & vbCrLf
                    Err.Clear
                    Set rsU = Nothing: Set rsU = co.GetBusinessObject(300)
                Else
                    cntOK = cntOK + nb
                End If
                On Error GoTo ErrApp
                lot = "": nb = 0
                DoEvents
            End If
        Next a
        Set rsU = Nothing

        ' Cascade: recalculer les listes liees
        Dim bSQL As String
        bSQL = "(CASE WHEN x.""BasePLNum"" = -1 THEN (SELECT o.""LastPurPrc"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
               " WHEN x.""BasePLNum"" = -2 THEN (SELECT o.""LstEvlPric"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
               " ELSE (SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = x.""ItemCode"" AND pb.""PriceList"" = x.""BasePLNum"") END)"
        Set rsU = co.GetBusinessObject(300)
        Dim numVague As Long
        For numVague = 1 To 5
            lot = "": nb = 0
            For a = 1 To nbArt
                If lot <> "" Then lot = lot & ","
                lot = lot & "'" & Replace(artCodes(a), "'", "''") & "'"
                nb = nb + 1
                If nb = 300 Or a = nbArt Then
                    On Error Resume Next
                    CallByName rsU, "DoQuery", VbMethod, _
                        "UPDATE ""ITM1"" AS x SET ""Price"" = ROUND(" & bSQL & " * x.""Factor"", 2)" & _
                        " WHERE x.""ItemCode"" IN (" & lot & ") AND x.""Factor"" > 0 AND x.""BasePLNum"" > 0" & _
                        " AND x.""BasePLNum"" <> x.""PriceList""" & _
                        " AND x.""Price"" <> ROUND(" & bSQL & " * x.""Factor"", 2)"
                    If Err.Number <> 0 Then Err.Clear
                    On Error GoTo ErrApp
                    lot = "": nb = 0
                End If
            Next a
        Next numVague
        Set rsU = Nothing

        WriteLog "FACTEUR: Fam " & ops(1, g) & " (SAP " & ops(5, g) & ") -> Liste " & ops(2, g) & " base=" & ops(4, g) & " facteur=" & ops(3, g) & " (" & nbArt & " articles)"
    Next g

    Dim endMsg As String
    endMsg = "Termine! " & cntOK & "/" & totalDone & " articles mis a jour."
    If errList <> "" Then endMsg = endMsg & vbCrLf & vbCrLf & "ERREURS:" & vbCrLf & errList
    WriteLog "FACTEUR TERMINE: " & cntOK & "/" & totalDone
    MsgBox endMsg, IIf(errList = "", vbInformation, vbExclamation)
    Application.StatusBar = "Termine - " & cntOK & "/" & totalDone & " articles"
    GoTo CleanApp

ErrApp:
    WriteLog "FACTEUR ERREUR: " & Err.Description
    MsgBox "Erreur: " & Err.Description, vbCritical
    Application.StatusBar = False
CleanApp:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.ScreenUpdating = True
End Sub

' ==========================================
'  APPLIQUER PRIX NET - Listes clients
' ==========================================
Public Sub AppliquerPrixNet()
    Dim wsPN As Worksheet: Set wsPN = ThisWorkbook.Sheets("Prix Net")

    Dim codes() As String, listes() As String, prix() As String
    Dim nbOps As Long: nbOps = 0
    Dim r As Long

    For r = 6 To 505
        Dim codeArt As Variant: codeArt = wsPN.Cells(r, 1).Value
        Dim prixNet As Variant: prixNet = wsPN.Cells(r, 2).Value
        Dim listeCible As Variant: listeCible = wsPN.Cells(r, 3).Value

        If codeArt <> "" And listeCible <> "" And prixNet <> "" Then
            nbOps = nbOps + 1
            ReDim Preserve codes(1 To nbOps)
            ReDim Preserve listes(1 To nbOps)
            ReDim Preserve prix(1 To nbOps)
            codes(nbOps) = CStr(codeArt)
            listes(nbOps) = CStr(listeCible)
            prix(nbOps) = CStr(prixNet)
        End If
    Next r

    If nbOps = 0 Then
        MsgBox "Aucune operation saisie." & vbCrLf & vbCrLf & _
               "Remplissez les colonnes:" & vbCrLf & _
               "A = Code Article, B = Prix net, C = Liste de prix", vbExclamation
        Exit Sub
    End If

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Exit Sub

    On Error GoTo ErrPN

    ' Charger descriptions pour le resume
    Dim msg As String, g As Long
    msg = "RESUME - " & nbOps & " prix net a appliquer (mode Manuel):" & vbCrLf & vbCrLf
    For g = 1 To nbOps
        msg = msg & codes(g) & " -> Liste " & listes(g) & " = " & prix(g) & "$" & vbCrLf
        If g >= 25 And nbOps > 25 Then
            msg = msg & "... et " & (nbOps - 25) & " autres" & vbCrLf
            Exit For
        End If
    Next g
    msg = msg & vbCrLf & "Price=net (sans toucher BasePLNum/Factor)" & vbCrLf & _
          "CONFIRMER l'application?"

    If MsgBox(msg, vbYesNo + vbQuestion, "Confirmer Prix Net") <> vbYes Then
        GoTo CleanPN
    End If

    Dim cntOK As Long: cntOK = 0

    For g = 1 To nbOps
        Application.StatusBar = "Prix net " & g & "/" & nbOps & " - " & codes(g) & " Liste " & listes(g) & "..."
        Dim sql As String
        sql = "UPDATE ""ITM1"" SET ""Price"" = " & Replace(prix(g), ",", ".") & _
              ", ""BasePLNum"" = " & listes(g) & ", ""Factor"" = 1" & _
              " WHERE ""PriceList"" = " & listes(g) & _
              " AND ""ItemCode"" = '" & Replace(codes(g), "'", "''") & "'"
        Dim rsUpd As Object
        Set rsUpd = co.GetBusinessObject(300)
        CallByName rsUpd, "DoQuery", VbMethod, sql
        Set rsUpd = Nothing
        WriteLog "PRIX NET: " & codes(g) & " -> Liste " & listes(g) & " prix=" & prix(g)
        cntOK = cntOK + 1
    Next g

    WriteLog "PRIX NET TERMINE: " & cntOK & " prix net appliques"
    MsgBox "Termine! " & cntOK & " prix net appliques (mode Manuel).", vbInformation
    Application.StatusBar = "Termine - " & cntOK & " prix net appliques"
    GoTo CleanPN

ErrPN:
    WriteLog "PRIX NET ERREUR: " & Err.Description
    MsgBox "Erreur: " & Err.Description, vbCritical
    Application.StatusBar = False
CleanPN:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.ScreenUpdating = True
End Sub

' ==========================================
'  APPLIQUER IMPORT FINITION
' ==========================================
Public Sub AppliquerImportFinition()
    Dim wsFI As Worksheet: Set wsFI = ThisWorkbook.Sheets("Import Finition")

    ' Detecter dynamiquement les colonnes avec un # de liste (row 4, B a T)
    Dim nbCol As Long: nbCol = 0
    Dim colIdx() As Long, lstNum() As Long, baseNum() As Long
    Dim c As Long
    For c = 2 To 12
        Dim lv As Variant: lv = wsFI.Cells(4, c).Value
        If lv <> "" And IsNumeric(lv) Then
            nbCol = nbCol + 1
            ReDim Preserve colIdx(1 To nbCol)
            ReDim Preserve lstNum(1 To nbCol)
            ReDim Preserve baseNum(1 To nbCol)
            colIdx(nbCol) = c
            lstNum(nbCol) = CLng(lv)
            Dim bv As Variant: bv = wsFI.Cells(5, c).Value
            If bv = "" Or LCase(CStr(bv)) = "prix net" Then
                baseNum(nbCol) = 0
            ElseIf IsNumeric(bv) Then
                baseNum(nbCol) = CLng(bv)
            Else
                baseNum(nbCol) = 0
            End If
        End If
    Next c
    If nbCol = 0 Then
        MsgBox "Aucune liste configuree en ligne 4." & vbCrLf & "Inscrivez les numeros de listes dans la rangee 4 (B, C, D...)", vbExclamation
        Exit Sub
    End If

    Dim items() As String, nbItems As Long: nbItems = 0
    Dim r As Long
    For r = 8 To 2007
        If wsFI.Cells(r, 1).Value <> "" Then
            nbItems = nbItems + 1
            ReDim Preserve items(1 To nbItems)
            items(nbItems) = CStr(wsFI.Cells(r, 1).Value)
        End If
    Next r

    If nbItems = 0 Then
        MsgBox "Aucun code article saisi.", vbExclamation
        Exit Sub
    End If

    Dim totalOps As Long: totalOps = 0
    For r = 8 To 7 + nbItems
        For c = 1 To nbCol
            If wsFI.Cells(r, colIdx(c)).Value <> "" Then totalOps = totalOps + 1
        Next c
    Next r

    Dim msg As String
    msg = "IMPORT FINITION - " & nbItems & " articles, " & totalOps & " operations:" & vbCrLf & vbCrLf & "Listes: "
    For c = 1 To nbCol
        msg = msg & lstNum(c)
        If baseNum(c) = 0 Then msg = msg & " (prix net)" Else msg = msg & " (base " & baseNum(c) & ")"
        If c < nbCol Then msg = msg & ", "
    Next c
    msg = msg & vbCrLf & vbCrLf
    Dim mx As Long: mx = nbItems: If mx > 15 Then mx = 15
    For r = 1 To mx
        msg = msg & items(r) & vbCrLf
    Next r
    If nbItems > 15 Then msg = msg & "... et " & (nbItems - 15) & " autres" & vbCrLf
    msg = msg & vbCrLf & "CONFIRMER?"

    If MsgBox(msg, vbYesNo + vbQuestion, "Confirmer Import Finition") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Exit Sub

    Dim cntOK As Long: cntOK = 0
    Dim cntErr As Long: cntErr = 0
    Dim sql As String
    Dim rs As Object: Set rs = co.GetBusinessObject(300)
    Dim qCount As Long: qCount = 0

    Dim modItems As Object: Set modItems = CreateObject("Scripting.Dictionary")

    For r = 8 To 7 + nbItems
        Dim itemCode As String: itemCode = Replace(CStr(wsFI.Cells(r, 1).Value), "'", "''")

        For c = 1 To nbCol
            Dim cellVal As Variant: cellVal = wsFI.Cells(r, colIdx(c)).Value
            If cellVal <> "" Then
                Dim valStr As String: valStr = CStr(cellVal)
                valStr = Replace(valStr, "$", "")
                valStr = Replace(valStr, " ", "")
                valStr = Replace(valStr, ",", "")
                If baseNum(c) = 0 Then
                    sql = "UPDATE ""ITM1"" SET ""Price"" = " & valStr & _
                          ", ""BasePLNum"" = " & lstNum(c) & ", ""Factor"" = 1" & _
                          " WHERE ""PriceList"" = " & lstNum(c) & " AND ""ItemCode"" = '" & itemCode & "'"
                Else
                    Dim factVal As Double: factVal = CDbl(valStr)
                    sql = "UPDATE ""ITM1"" SET ""BasePLNum"" = " & baseNum(c) & ", ""Factor"" = " & Trim(Str(factVal)) & _
                          ", ""Price"" = ROUND((SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = '" & itemCode & "'" & _
                          " AND pb.""PriceList"" = " & baseNum(c) & ") * " & Trim(Str(factVal)) & ", 2)" & _
                          " WHERE ""PriceList"" = " & lstNum(c) & " AND ""ItemCode"" = '" & itemCode & "'"
                    If Not modItems.Exists(itemCode) Then modItems.Add itemCode, True
                End If
                On Error Resume Next
                CallByName rs, "DoQuery", VbMethod, sql
                If Err.Number <> 0 Then
                    Err.Clear
                    Set rs = Nothing: Set rs = co.GetBusinessObject(300)
                    CallByName rs, "DoQuery", VbMethod, sql
                    If Err.Number <> 0 Then
                        cntErr = cntErr + 1
                        WriteLog "FINITION ERR: " & itemCode & " L" & lstNum(c) & " - " & Err.Description
                        Err.Clear
                    Else
                        cntOK = cntOK + 1
                    End If
                Else
                    cntOK = cntOK + 1
                End If
                On Error GoTo ErrFI
                qCount = qCount + 1
                If qCount Mod 300 = 0 Then
                    Set rs = Nothing
                    co.Disconnect: Set co = Nothing
                    Set co = ConnectSAP()
                    Set rs = co.GetBusinessObject(300)
                End If
            End If
        Next c

        If r Mod 10 = 0 Then Application.StatusBar = "Import Finition " & (cntOK + cntErr) & "/" & totalOps & " (" & r - 7 & "/" & nbItems & " articles)..."
    Next r

    ' --- Cascade: recalculer les listes liees aux listes modifiees ---
    If modItems.Count > 0 Then
        Dim bSQL As String
        bSQL = "(CASE WHEN x.""BasePLNum"" = -1 THEN (SELECT o.""LastPurPrc"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
               " WHEN x.""BasePLNum"" = -2 THEN (SELECT o.""LstEvlPric"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
               " ELSE (SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = x.""ItemCode"" AND pb.""PriceList"" = x.""BasePLNum"") END)"
        Dim mk As Variant, lot As String, nb As Long, vi As Long
        Dim mKeys As Variant: mKeys = modItems.keys
        Dim numVague As Long
        For numVague = 1 To 5
            lot = "": nb = 0
            For vi = 0 To modItems.Count - 1
                If lot <> "" Then lot = lot & ","
                lot = lot & "'" & CStr(mKeys(vi)) & "'"
                nb = nb + 1
                If nb = 300 Or vi = modItems.Count - 1 Then
                    Application.StatusBar = "Cascade vague " & numVague & "..."
                    On Error Resume Next
                    CallByName rs, "DoQuery", VbMethod, _
                        "UPDATE ""ITM1"" AS x SET ""Price"" = ROUND(" & bSQL & " * x.""Factor"", 2)" & _
                        " WHERE x.""ItemCode"" IN (" & lot & ") AND x.""Factor"" > 0 AND x.""BasePLNum"" > 0" & _
                        " AND x.""BasePLNum"" <> x.""PriceList""" & _
                        " AND x.""Price"" <> ROUND(" & bSQL & " * x.""Factor"", 2)"
                    If Err.Number <> 0 Then Err.Clear
                    On Error GoTo ErrFI
                    lot = "": nb = 0
                End If
            Next vi
            DoEvents
        Next numVague
    End If
    Set rs = Nothing

    WriteLog "IMPORT FINITION TERMINE: " & cntOK & " OK, " & cntErr & " erreurs (" & nbItems & " articles)"
    If cntErr > 0 Then
        MsgBox "Termine! " & cntOK & " OK, " & cntErr & " erreurs sur " & nbItems & " articles." & vbCrLf & "Voir le log pour details.", vbExclamation
    Else
        MsgBox "Termine! " & cntOK & " operations sur " & nbItems & " articles.", vbInformation
    End If
    Application.StatusBar = "Termine - " & cntOK & " OK, " & cntErr & " erreurs"
    GoTo CleanFI
ErrFI:
    WriteLog "IMPORT FINITION ERREUR: " & Err.Description
    MsgBox "Erreur: " & Err.Description, vbCritical
    Application.StatusBar = False
CleanFI:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.ScreenUpdating = True
End Sub

' ==========================================
'  APPLIQUER PRIX SPECIAUX PAR PARTENAIRE
' ==========================================
Public Sub AppliquerPrixSpeciaux()
    Dim wsSP As Worksheet: Set wsSP = ThisWorkbook.Sheets("Prix Speciaux")

    Dim cardCodes() As String, itemCodes() As String, prix() As String
    Dim devises() As String, dateDe() As String, dateA() As String, listes() As String
    Dim nbOps As Long: nbOps = 0
    Dim r As Long

    For r = 6 To 505
        Dim cc As Variant: cc = wsSP.Cells(r, 1).Value
        Dim ic As Variant: ic = wsSP.Cells(r, 2).Value
        Dim pr As Variant: pr = wsSP.Cells(r, 3).Value

        If cc <> "" And ic <> "" And pr <> "" Then
            nbOps = nbOps + 1
            ReDim Preserve cardCodes(1 To nbOps)
            ReDim Preserve itemCodes(1 To nbOps)
            ReDim Preserve prix(1 To nbOps)
            ReDim Preserve devises(1 To nbOps)
            ReDim Preserve dateDe(1 To nbOps)
            ReDim Preserve dateA(1 To nbOps)
            ReDim Preserve listes(1 To nbOps)
            cardCodes(nbOps) = CStr(cc)
            itemCodes(nbOps) = CStr(ic)
            prix(nbOps) = Replace(CStr(pr), ",", ".")

            Dim dv As Variant: dv = wsSP.Cells(r, 4).Value
            If dv = "" Then devises(nbOps) = "$" Else devises(nbOps) = CStr(dv)

            Dim dd As Variant: dd = wsSP.Cells(r, 5).Value
            If IsDate(dd) Then
                dateDe(nbOps) = Format(CDate(dd), "yyyymmdd")
            ElseIf dd <> "" Then
                dateDe(nbOps) = Replace(Replace(CStr(dd), "-", ""), "/", "")
            Else
                dateDe(nbOps) = Format(Date, "yyyymmdd")
            End If

            Dim da As Variant: da = wsSP.Cells(r, 6).Value
            If IsDate(da) Then
                dateA(nbOps) = Format(CDate(da), "yyyymmdd")
            ElseIf da <> "" Then
                dateA(nbOps) = Replace(Replace(CStr(da), "-", ""), "/", "")
            Else
                dateA(nbOps) = "20991231"
            End If

            Dim ls As Variant: ls = wsSP.Cells(r, 7).Value
            If ls = "" Then listes(nbOps) = "4" Else listes(nbOps) = CStr(ls)
        End If
    Next r

    If nbOps = 0 Then
        MsgBox "Aucune operation saisie." & vbCrLf & vbCrLf & _
               "Remplissez les colonnes:" & vbCrLf & _
               "A = Code Client, B = Code Article, C = Prix" & vbCrLf & _
               "D = Devise ($ par defaut), E = Date debut, F = Date fin, G = Liste (4 par defaut)", vbExclamation
        Exit Sub
    End If

    Dim msg As String, g As Long
    msg = "PRIX SPECIAUX - " & nbOps & " lignes a importer:" & vbCrLf & vbCrLf
    Dim mx As Long: mx = nbOps: If mx > 20 Then mx = 20
    For g = 1 To mx
        msg = msg & cardCodes(g) & " / " & itemCodes(g) & " = " & prix(g) & devises(g) & " (L" & listes(g) & ")" & vbCrLf
    Next g
    If nbOps > 20 Then msg = msg & "... et " & (nbOps - 20) & " autres" & vbCrLf
    msg = msg & vbCrLf & "Ecriture dans OSPP + SPP1." & vbCrLf & "CONFIRMER?"

    If MsgBox(msg, vbYesNo + vbQuestion, "Confirmer Prix Speciaux") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Exit Sub

    On Error GoTo ErrSP
    Dim cntOK As Long: cntOK = 0
    Dim sql As String

    For g = 1 To nbOps
        Application.StatusBar = "Prix special " & g & "/" & nbOps & " - " & cardCodes(g) & " / " & itemCodes(g) & "..."
        Dim cCard As String: cCard = Replace(cardCodes(g), "'", "''")
        Dim cItem As String: cItem = Replace(itemCodes(g), "'", "''")

        ' 1) OSPP header - check if exists
        Dim rsChk As Object: Set rsChk = RunQuery(co, _
            "SELECT COUNT(*) AS ""CNT"" FROM ""OSPP"" WHERE ""CardCode"" = '" & cCard & "' AND ""ItemCode"" = '" & cItem & "' AND ""ListNum"" = " & listes(g))
        Dim cnt As Long: cnt = CLng(GF(rsChk, "CNT"))
        Set rsChk = Nothing

        If cnt = 0 Then
            sql = "INSERT INTO ""OSPP"" (""CardCode"", ""ItemCode"", ""ListNum"", ""Currency"", ""AutoUpdt"", ""Price"") VALUES ('" & _
                  cCard & "', '" & cItem & "', " & listes(g) & ", '" & devises(g) & "', 'N', " & prix(g) & ")"
            Dim rsI As Object: Set rsI = co.GetBusinessObject(300)
            CallByName rsI, "DoQuery", VbMethod, sql
            Set rsI = Nothing
        End If

        ' 2) SPP1 - check overlap: existing line where dates cross with new range
        Dim rsChk2 As Object: Set rsChk2 = RunQuery(co, _
            "SELECT COUNT(*) AS ""CNT"" FROM ""SPP1"" WHERE ""ItemCode"" = '" & cItem & "' AND ""CardCode"" = '" & cCard & _
            "' AND ""ListNum"" = " & listes(g) & " AND ""FromDate"" <= '" & dateA(g) & "' AND ""ToDate"" >= '" & dateDe(g) & "'")
        Dim cnt2 As Long: cnt2 = CLng(GF(rsChk2, "CNT"))
        Set rsChk2 = Nothing

        If cnt2 > 0 Then
            sql = "UPDATE ""SPP1"" SET ""Price"" = " & prix(g) & ", ""Currency"" = '" & devises(g) & _
                  "', ""FromDate"" = '" & dateDe(g) & "', ""ToDate"" = '" & dateA(g) & _
                  "', ""AutoUpdt"" = 'N' WHERE ""ItemCode"" = '" & cItem & "' AND ""CardCode"" = '" & cCard & _
                  "' AND ""ListNum"" = " & listes(g) & " AND ""FromDate"" <= '" & dateA(g) & "' AND ""ToDate"" >= '" & dateDe(g) & "'"
        Else
            Dim rsLN As Object: Set rsLN = RunQuery(co, _
                "SELECT IFNULL(MAX(""LINENUM""), -1) + 1 AS ""NXT"" FROM ""SPP1"" WHERE ""ItemCode"" = '" & cItem & "' AND ""CardCode"" = '" & cCard & "'")
            Dim nxtLine As Long: nxtLine = CLng(GF(rsLN, "NXT"))
            Set rsLN = Nothing

            sql = "INSERT INTO ""SPP1"" (""ItemCode"", ""CardCode"", ""LINENUM"", ""Currency"", ""AutoUpdt"", ""ToDate"", ""Discount"", ""Price"", ""FromDate"", ""ListNum"") VALUES ('" & _
                  cItem & "', '" & cCard & "', " & nxtLine & ", '" & devises(g) & "', 'N', '" & dateA(g) & "', 0, " & prix(g) & ", '" & dateDe(g) & "', " & listes(g) & ")"
        End If

        Dim rsSP As Object: Set rsSP = co.GetBusinessObject(300)
        CallByName rsSP, "DoQuery", VbMethod, sql
        Set rsSP = Nothing

        sql = "UPDATE ""OSPP"" SET ""Price"" = " & prix(g) & " WHERE ""CardCode"" = '" & cCard & "' AND ""ItemCode"" = '" & cItem & "' AND ""ListNum"" = " & listes(g)
        Dim rsUpO As Object: Set rsUpO = co.GetBusinessObject(300)
        CallByName rsUpO, "DoQuery", VbMethod, sql
        Set rsUpO = Nothing

        WriteLog "PRIX SPECIAL: " & cardCodes(g) & " / " & itemCodes(g) & " = " & prix(g) & devises(g) & " L" & listes(g) & " " & dateDe(g) & "-" & dateA(g)
        cntOK = cntOK + 1
    Next g

    WriteLog "PRIX SPECIAUX TERMINE: " & cntOK & " prix speciaux importes"
    MsgBox "Termine! " & cntOK & " prix speciaux importes (OSPP + SPP1).", vbInformation
    Application.StatusBar = "Termine - " & cntOK & " prix speciaux importes"
    GoTo CleanSP

ErrSP:
    WriteLog "PRIX SPECIAUX ERREUR: " & Err.Description
    MsgBox "Erreur: " & Err.Description, vbCritical
    Application.StatusBar = False
CleanSP:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.ScreenUpdating = True
End Sub

' ==========================================
'  APPLIQUER REMISE PAR QUANTITE ET PERIODE
' ==========================================
Public Sub AppliquerRemiseQte()
    Dim wsRQ As Worksheet: Set wsRQ = ThisWorkbook.Sheets("Remise Qte")

    Dim itemCodes() As String
    Dim prix() As String, devises() As String, dateDe() As String
    Dim dateA() As String, listes() As String
    Dim nbOps As Long: nbOps = 0
    Dim r As Long

    For r = 6 To 505
        Dim ic As Variant: ic = wsRQ.Cells(r, 1).Value
        Dim pr As Variant: pr = wsRQ.Cells(r, 2).Value

        If ic <> "" And pr <> "" Then
            nbOps = nbOps + 1
            ReDim Preserve itemCodes(1 To nbOps)
            ReDim Preserve prix(1 To nbOps)
            ReDim Preserve devises(1 To nbOps)
            ReDim Preserve dateDe(1 To nbOps)
            ReDim Preserve dateA(1 To nbOps)
            ReDim Preserve listes(1 To nbOps)
            itemCodes(nbOps) = CStr(ic)
            prix(nbOps) = Replace(CStr(pr), ",", ".")

            Dim dv As Variant: dv = wsRQ.Cells(r, 3).Value
            If dv = "" Then devises(nbOps) = "$" Else devises(nbOps) = CStr(dv)

            Dim dd As Variant: dd = wsRQ.Cells(r, 4).Value
            If IsDate(dd) Then
                dateDe(nbOps) = Format(CDate(dd), "yyyymmdd")
            ElseIf dd <> "" Then
                dateDe(nbOps) = Replace(Replace(CStr(dd), "-", ""), "/", "")
            Else
                dateDe(nbOps) = Format(Date, "yyyymmdd")
            End If

            Dim da As Variant: da = wsRQ.Cells(r, 5).Value
            If IsDate(da) Then
                dateA(nbOps) = Format(CDate(da), "yyyymmdd")
            ElseIf da <> "" Then
                dateA(nbOps) = Replace(Replace(CStr(da), "-", ""), "/", "")
            Else
                dateA(nbOps) = "20991231"
            End If

            Dim ls As Variant: ls = wsRQ.Cells(r, 6).Value
            If ls = "" Then listes(nbOps) = "4" Else listes(nbOps) = CStr(CLng(ls))
        End If
    Next r

    If nbOps = 0 Then
        MsgBox "Aucune operation saisie." & vbCrLf & vbCrLf & _
               "Remplissez les colonnes:" & vbCrLf & _
               "A = Code Article, B = Prix, C = Devise ($ par defaut)" & vbCrLf & _
               "D = Date debut, E = Date fin, F = Liste de prix (4 par defaut)", vbExclamation
        Exit Sub
    End If

    Dim msg As String, g As Long
    msg = "REMISE QTE/PERIODE - " & nbOps & " lignes a importer:" & vbCrLf & vbCrLf
    Dim mx As Long: mx = nbOps: If mx > 20 Then mx = 20
    For g = 1 To mx
        msg = msg & itemCodes(g) & " = " & prix(g) & devises(g) & " (Liste *" & listes(g) & ") " & dateDe(g) & "-" & dateA(g) & vbCrLf
    Next g
    If nbOps > 20 Then msg = msg & "... et " & (nbOps - 20) & " autres" & vbCrLf
    msg = msg & vbCrLf & "Ecriture dans OSPP + SPP1 (CardCode = *Liste)." & vbCrLf & "CONFIRMER?"

    If MsgBox(msg, vbYesNo + vbQuestion, "Confirmer Remise Qte/Periode") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Exit Sub

    On Error GoTo ErrRQ
    Dim cntOK As Long: cntOK = 0
    Dim sql As String

    For g = 1 To nbOps
        Dim cCard As String: cCard = "*" & listes(g)
        Dim cItem As String: cItem = Replace(itemCodes(g), "'", "''")
        Application.StatusBar = "Remise qte " & g & "/" & nbOps & " - *" & listes(g) & " / " & itemCodes(g) & "..."

        ' 1) OSPP header - check if exists
        Dim rsChk As Object: Set rsChk = RunQuery(co, _
            "SELECT COUNT(*) AS ""CNT"" FROM ""OSPP"" WHERE ""CardCode"" = '" & cCard & "' AND ""ItemCode"" = '" & cItem & "' AND ""ListNum"" = " & listes(g))
        Dim cnt As Long: cnt = CLng(GF(rsChk, "CNT"))
        Set rsChk = Nothing

        If cnt = 0 Then
            sql = "INSERT INTO ""OSPP"" (""CardCode"", ""ItemCode"", ""ListNum"", ""Currency"", ""AutoUpdt"", ""Price"") VALUES ('" & _
                  cCard & "', '" & cItem & "', " & listes(g) & ", '" & devises(g) & "', 'N', 0)"
            Dim rsI As Object: Set rsI = co.GetBusinessObject(300)
            CallByName rsI, "DoQuery", VbMethod, sql
            Set rsI = Nothing
        End If

        ' 2) SPP1 - check overlap: existing line where dates cross with new range
        Dim rsChk2 As Object: Set rsChk2 = RunQuery(co, _
            "SELECT COUNT(*) AS ""CNT"" FROM ""SPP1"" WHERE ""ItemCode"" = '" & cItem & "' AND ""CardCode"" = '" & cCard & _
            "' AND ""ListNum"" = " & listes(g) & " AND ""FromDate"" <= '" & dateA(g) & "' AND ""ToDate"" >= '" & dateDe(g) & "'")
        Dim cnt2 As Long: cnt2 = CLng(GF(rsChk2, "CNT"))
        Set rsChk2 = Nothing

        If cnt2 > 0 Then
            sql = "UPDATE ""SPP1"" SET ""Price"" = " & prix(g) & ", ""Currency"" = '" & devises(g) & _
                  "', ""FromDate"" = '" & dateDe(g) & "', ""ToDate"" = '" & dateA(g) & _
                  "', ""AutoUpdt"" = 'N' WHERE ""ItemCode"" = '" & cItem & "' AND ""CardCode"" = '" & cCard & _
                  "' AND ""ListNum"" = " & listes(g) & " AND ""FromDate"" <= '" & dateA(g) & "' AND ""ToDate"" >= '" & dateDe(g) & "'"
        Else
            Dim rsLN As Object: Set rsLN = RunQuery(co, _
                "SELECT IFNULL(MAX(""LINENUM""), -1) + 1 AS ""NXT"" FROM ""SPP1"" WHERE ""ItemCode"" = '" & cItem & "' AND ""CardCode"" = '" & cCard & "'")
            Dim nxtLine As Long: nxtLine = CLng(GF(rsLN, "NXT"))
            Set rsLN = Nothing

            sql = "INSERT INTO ""SPP1"" (""ItemCode"", ""CardCode"", ""LINENUM"", ""Currency"", ""AutoUpdt"", ""ToDate"", ""Discount"", ""Price"", ""FromDate"", ""ListNum"") VALUES ('" & _
                  cItem & "', '" & cCard & "', " & nxtLine & ", '" & devises(g) & "', 'N', '" & dateA(g) & "', 0, " & prix(g) & ", '" & dateDe(g) & "', " & listes(g) & ")"
        End If

        Dim rsRQ As Object: Set rsRQ = co.GetBusinessObject(300)
        CallByName rsRQ, "DoQuery", VbMethod, sql
        Set rsRQ = Nothing

        WriteLog "REMISE QTE: *" & listes(g) & " / " & itemCodes(g) & " = " & prix(g) & devises(g) & " L" & listes(g) & " " & dateDe(g) & "-" & dateA(g)
        cntOK = cntOK + 1
    Next g

    WriteLog "REMISE QTE TERMINE: " & cntOK & " remises importees"
    MsgBox "Termine! " & cntOK & " remises par periode importees (OSPP + SPP1).", vbInformation
    Application.StatusBar = "Termine - " & cntOK & " remises importees"
    GoTo CleanRQ

ErrRQ:
    WriteLog "REMISE QTE ERREUR: " & Err.Description
    MsgBox "Erreur: " & Err.Description, vbCritical
    Application.StatusBar = False
CleanRQ:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.ScreenUpdating = True
End Sub

Public Sub ToutEffacer()
    If MsgBox("Effacer TOUTES les donnees saisies sur tous les onglets?" & vbCrLf & vbCrLf & _
              "- Facteurs" & vbCrLf & _
              "- Prix Net" & vbCrLf & _
              "- Import Finition" & vbCrLf & _
              "- Prix Speciaux" & vbCrLf & _
              "- Remise Qte" & vbCrLf & vbCrLf & _
              "(Les onglets Groupes et Listes ne sont pas touches)", _
              vbYesNo + vbExclamation, "Tout Effacer") <> vbYes Then Exit Sub

    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Dim rr As Long
    Set ws = ThisWorkbook.Sheets("Facteurs")
    ws.Range("A6:A505").ClearContents
    ws.Range("C6:E505").ClearContents
    ws.Range("A6:E505").Interior.Color = &HE0FFFF
    For rr = 7 To 505 Step 2
        ws.Range("A" & rr & ":E" & rr).Interior.Color = &HFFF8F0
    Next rr

    Set ws = ThisWorkbook.Sheets("Prix Net")
    ws.Range("A6:C505").ClearContents
    ws.Range("A6:C505").Interior.Color = &HE0FFFF
    For rr = 7 To 505 Step 2
        ws.Range("A" & rr & ":C" & rr).Interior.Color = &HFFF8F0
    Next rr

    Set ws = ThisWorkbook.Sheets("Import Finition")
    ws.Range("A8:L2007").ClearContents
    ws.Range("A8:L2007").Interior.Color = &HE0FFFF
    For rr = 9 To 2007 Step 2
        ws.Range("A" & rr & ":L" & rr).Interior.Color = &HFFF8F0
    Next rr

    Set ws = ThisWorkbook.Sheets("Prix Speciaux")
    ws.Range("A6:G505").ClearContents
    ws.Range("A6:G505").Interior.Color = &HE0FFFF
    For rr = 7 To 505 Step 2
        ws.Range("A" & rr & ":G" & rr).Interior.Color = &HFFF8F0
    Next rr

    Set ws = ThisWorkbook.Sheets("Remise Qte")
    ws.Range("A6:F505").ClearContents
    ws.Range("A6:F505").Interior.Color = &HE0FFE0
    For rr = 7 To 505 Step 2
        ws.Range("A" & rr & ":F" & rr).Interior.Color = &HF0FFF0
    Next rr

    Application.ScreenUpdating = True
    MsgBox "Toutes les donnees ont ete effacees!", vbInformation
End Sub

Public Sub TestUpdateSQL()
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Exit Sub

    Dim rs As Object: Set rs = co.GetBusinessObject(300)
    On Error Resume Next
    CallByName rs, "DoQuery", VbMethod, "UPDATE ""ITM1"" SET ""Factor"" = 1 WHERE ""ItemCode"" = 'ZZZZTEST' AND 1=0"
    If Err.Number <> 0 Then
        MsgBox "UPDATE refuse: " & Err.Description, vbExclamation
    Else
        MsgBox "UPDATE SQL permis! On peut optimiser.", vbInformation
    End If
    On Error GoTo 0
    co.Disconnect: Set co = Nothing
End Sub
'@

try {
    $vbMod = $wb.VBProject.VBComponents.Add(1)
    $vbMod.Name = "ModGestionPrix"
    $vbMod.CodeModule.AddFromString($vbaCode)
    Write-Host "VBA injecte avec succes!"
} catch {
    Write-Host "ERREUR injection VBA: $($_.Exception.Message)"
    Write-Host "Verifiez que 'Acces approuve au modele objet VBA' est active dans Excel."
    exit 1
}

# Inject Worksheet_Change into Import Finition sheet code-behind
$sheetChangeCode = @'
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Row <> 4 And Target.Row <> 5 Then Exit Sub
    If Target.Column < 2 Or Target.Column > 12 Then Exit Sub
    HighlightLinkedLists
End Sub

Private Sub HighlightLinkedLists()
    Dim ws As Worksheet: Set ws = Me
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, 14).End(xlUp).Row
    If lr < 8 Then Exit Sub
    ws.Range("N8:Q" & lr).Interior.Color = RGB(255, 255, 255)
    Dim usedLists As Object: Set usedLists = CreateObject("Scripting.Dictionary")
    Dim c As Long
    For c = 2 To 12
        Dim lv As Variant: lv = ws.Cells(4, c).Value
        If lv <> "" And IsNumeric(lv) Then usedLists(CLng(lv)) = True
    Next c
    Dim baseMap As Object: Set baseMap = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 8 To lr
        Dim ln As Variant: ln = ws.Cells(r, 14).Value
        Dim bn As Variant: bn = ws.Cells(r, 16).Value
        If ln <> "" And IsNumeric(ln) And bn <> "" And IsNumeric(bn) Then
            baseMap(CLng(ln)) = CLng(bn)
        End If
    Next r
    Dim linked As Object: Set linked = CreateObject("Scripting.Dictionary")
    Dim k As Variant
    For Each k In baseMap.Keys
        Dim cur As Long: cur = CLng(k)
        Dim depth As Long: depth = 0
        Do While baseMap.Exists(cur) And depth < 20
            If usedLists.Exists(CLng(baseMap(cur))) Then
                linked(CLng(k)) = True
                Exit Do
            End If
            cur = CLng(baseMap(cur))
            depth = depth + 1
        Loop
    Next k
    For r = 8 To lr
        Dim listNum As Variant: listNum = ws.Cells(r, 14).Value
        If listNum <> "" And IsNumeric(listNum) Then
            If usedLists.Exists(CLng(listNum)) Then
                ws.Range("N" & r & ":Q" & r).Interior.Color = RGB(173, 216, 230)
            ElseIf linked.Exists(CLng(listNum)) Then
                ws.Range("N" & r & ":Q" & r).Interior.Color = RGB(220, 240, 255)
            End If
        End If
    Next r
End Sub
'@

try {
    $finiCodeName = $wsFini.CodeName
    $vbSheet = $wb.VBProject.VBComponents.Item($finiCodeName)
    $vbSheet.CodeModule.AddFromString($sheetChangeCode)
    Write-Host "Worksheet_Change injecte dans Import Finition ($finiCodeName)!"
} catch {
    Write-Host "Note: Worksheet_Change non injecte: $($_.Exception.Message)"
}

# Sauvegarder en xlsm
$wb.SaveAs($xlsmPath, 52)
Write-Host "Fichier sauvegarde: $xlsmPath"
Write-Host ""
Write-Host "====================================="
Write-Host "  GestionPrix.xlsm cree et ouvert!"
Write-Host "  Macros (Alt+F8):"
Write-Host "    - ChargerGroupesEtListes : Charge groupes + listes de SAP"
Write-Host "    - AppliquerFacteurs      : Applique les facteurs saisis"
Write-Host "    - AppliquerPrixNet       : Applique les prix net clients"
Write-Host "    - AppliquerImportFinition: Import finition (prix net + facteurs)"
Write-Host "    - AppliquerPrixSpeciaux  : Prix speciaux par partenaire (OSPP+SPP1)"
Write-Host "    - AppliquerRemiseQte    : Remise par quantite et periode (OSPP+SPP1, *Liste)"
Write-Host "    - ToutEffacer           : Efface toutes les donnees saisies"
Write-Host "====================================="
