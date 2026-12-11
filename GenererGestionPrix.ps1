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
if (Test-Path $xlsmPath) { Remove-Item $xlsmPath -Force }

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
$wsRech = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsRQ)
$wsRech.Name = "Recherche article"
$wsVP = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsRech)
$wsVP.Name = "Ventes a perte"
$wsInc = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wsVP)
$wsInc.Name = "Prix incoherents"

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

# ===== ONGLET RECHERCHE ARTICLE =====
$wsRech.Cells(1,1).Value2 = "RECHERCHE PAR ARTICLE - Prix de vente < Cout retenu"
$wsRech.Cells(1,1).Font.Bold = $true
$wsRech.Cells(1,1).Font.Size = 14
$wsRech.Cells(2,1).Value2 = "Article(s):"
$wsRech.Cells(2,1).Font.Bold = $true
$wsRech.Range("B2").Interior.Color = 0xFFFFE0
$wsRech.Cells(3,1).Value2 = "Profit min %:"
$wsRech.Cells(3,1).Font.Bold = $true
$wsRech.Range("B3").Interior.Color = 0xFFFFE0
$wsRech.Cells(2,5).Value2 = "Cout moyen:"
$wsRech.Cells(3,5).Value2 = "Dern. achat:"
$wsRech.Cells(2,8).Value2 = "Base cout:"
$wsRech.Range("E2:E3,H2").Font.Bold = $true
$wsRech.Cells(2,9).Value2 = "Fourn.:"
# Validation list for I3
$dvI3 = $wsRech.Range("I3").Validation
$dvI3.Add(3, 1, 1, "Auto,Achat,Fourn.,Moyen")
$wsRech.Range("I3").Value2 = "Auto"

$xlButtonControl = 0
$hdrRech = @("Categorie","Groupe","Article","Designation","#Liste","Lie a","Facteur","Prix base","Prix vente","Ecart $","% Profit","Nom liste","Client","Nom client","Du","Au","Qte","Devise","Prix Net","% Marge","Cout retenu","Source cout","Dern. vente","Profit min $","Sous profit min","A perte","Vol. 12 mois")
Set-Headers $wsRech 5 1 $hdrRech 0x8B0000 0xFFFFFF
$wsRech.Columns("A:A").ColumnWidth = 14
$wsRech.Columns("B:B").ColumnWidth = 12
$wsRech.Columns("C:C").ColumnWidth = 14
$wsRech.Columns("D:D").ColumnWidth = 30
$wsRech.Columns("E:E").ColumnWidth = 7
$wsRech.Columns("F:F").ColumnWidth = 6
$wsRech.Columns("G:G").ColumnWidth = 8
$wsRech.Columns("H:H").ColumnWidth = 10
$wsRech.Columns("I:I").ColumnWidth = 10
$wsRech.Columns("J:J").ColumnWidth = 9
$wsRech.Columns("K:K").ColumnWidth = 9
$wsRech.Columns("L:L").ColumnWidth = 18
$wsRech.Columns("S:S").ColumnWidth = 8
$wsRech.Columns("T:T").ColumnWidth = 8
$wsRech.Columns("U:U").ColumnWidth = 10
$wsRech.Columns("V:V").ColumnWidth = 10

$btnR1 = $wsRech.Shapes.AddFormControl($xlButtonControl, 400, 5, 150, 22)
$btnR1.TextFrame.Characters().Text = "Rechercher article"
$btnR1.OnAction = "RechercherArticle"
$btnR2 = $wsRech.Shapes.AddFormControl($xlButtonControl, 400, 30, 150, 22)
$btnR2.TextFrame.Characters().Text = "Appliquer modifs"
$btnR2.OnAction = "AppliquerModifsArticle"
$btnR3 = $wsRech.Shapes.AddFormControl($xlButtonControl, 560, 5, 150, 22)
$btnR3.TextFrame.Characters().Text = "Copier structure"
$btnR3.OnAction = "CopierStructure"
$btnR4 = $wsRech.Shapes.AddFormControl($xlButtonControl, 560, 30, 150, 22)
$btnR4.TextFrame.Characters().Text = "Corriger incoherents"
$btnR4.OnAction = "CorrigerIncoherentsArticle"
$btnR5 = $wsRech.Shapes.AddFormControl($xlButtonControl, 720, 5, 170, 22)
$btnR5.TextFrame.Characters().Text = "Annuler derniere modif"
$btnR5.OnAction = "AnnulerDerniereModif"

# ===== ONGLET VENTES A PERTE =====
$wsVP.Cells(1,1).Value2 = "VENTES A PERTE - Prix de vente < Cout retenu"
$wsVP.Cells(1,1).Font.Bold = $true
$wsVP.Cells(1,1).Font.Size = 14
$wsVP.Cells(2,1).Value2 = "Groupe(s):"
$wsVP.Cells(2,1).Font.Bold = $true
$wsVP.Range("B2").Interior.Color = 0xFFFFE0
$wsVP.Cells(3,1).Value2 = "Profit min %:"
$wsVP.Cells(3,1).Font.Bold = $true
$wsVP.Range("B3").Interior.Color = 0xFFFFE0

Set-Headers $wsVP 5 1 $hdrRech 0x8B0000 0xFFFFFF
$wsVP.Columns("A:A").ColumnWidth = 14
$wsVP.Columns("B:B").ColumnWidth = 12
$wsVP.Columns("C:C").ColumnWidth = 14
$wsVP.Columns("D:D").ColumnWidth = 30
$wsVP.Columns("E:E").ColumnWidth = 7
$wsVP.Columns("F:F").ColumnWidth = 6
$wsVP.Columns("G:G").ColumnWidth = 8
$wsVP.Columns("H:H").ColumnWidth = 10
$wsVP.Columns("I:I").ColumnWidth = 10
$wsVP.Columns("J:J").ColumnWidth = 9
$wsVP.Columns("K:K").ColumnWidth = 9
$wsVP.Columns("L:L").ColumnWidth = 18
$wsVP.Columns("S:S").ColumnWidth = 8
$wsVP.Columns("T:T").ColumnWidth = 8
$wsVP.Columns("U:U").ColumnWidth = 10
$wsVP.Columns("V:V").ColumnWidth = 10

$btnV1 = $wsVP.Shapes.AddFormControl($xlButtonControl, 400, 5, 150, 22)
$btnV1.TextFrame.Characters().Text = "Lancer analyse"
$btnV1.OnAction = "AnalyserVentesPerte"
$btnV2 = $wsVP.Shapes.AddFormControl($xlButtonControl, 400, 30, 150, 22)
$btnV2.TextFrame.Characters().Text = "Appliquer modifs"
$btnV2.OnAction = "AppliquerModifsVentesPerte"
$btnV3 = $wsVP.Shapes.AddFormControl($xlButtonControl, 560, 5, 170, 22)
$btnV3.TextFrame.Characters().Text = "Corriger incoherents"
$btnV3.OnAction = "CorrigerIncoherentsVentesPerte"
$btnV4 = $wsVP.Shapes.AddFormControl($xlButtonControl, 560, 30, 170, 22)
$btnV4.TextFrame.Characters().Text = "Annuler derniere modif"
$btnV4.OnAction = "AnnulerDerniereModif"

# ===== ONGLET PRIX INCOHERENTS =====
$wsInc.Cells(1,1).Value2 = "PRIX INCOHERENTS - Listes a facteur dont prix <> prix base x facteur"
$wsInc.Cells(1,1).Font.Bold = $true
$wsInc.Cells(1,1).Font.Size = 14
$wsInc.Cells(2,1).Value2 = "Groupe(s):"
$wsInc.Cells(2,1).Font.Bold = $true
$wsInc.Range("B2").Interior.Color = 0xFFFFE0
$hdrInc = @("Article","Designation","Groupe","#Liste","Nom liste","Lie a","Facteur","Prix base","Prix actuel","Prix attendu","Ecart")
Set-Headers $wsInc 5 1 $hdrInc 0x660066 0xFFFFFF
$wsInc.Columns("A:A").ColumnWidth = 14
$wsInc.Columns("B:B").ColumnWidth = 30
$wsInc.Columns("C:C").ColumnWidth = 20
$wsInc.Columns("D:D").ColumnWidth = 7
$wsInc.Columns("E:E").ColumnWidth = 20
$wsInc.Columns("F:F").ColumnWidth = 6
$wsInc.Columns("G:G").ColumnWidth = 8
$wsInc.Columns("H:H").ColumnWidth = 10
$wsInc.Columns("I:I").ColumnWidth = 10
$wsInc.Columns("J:J").ColumnWidth = 10
$wsInc.Columns("K:K").ColumnWidth = 9

$btnI1 = $wsInc.Shapes.AddFormControl($xlButtonControl, 400, 5, 180, 22)
$btnI1.TextFrame.Characters().Text = "Chercher prix incoherents"
$btnI1.OnAction = "ChercherIncoherents"
$btnI2 = $wsInc.Shapes.AddFormControl($xlButtonControl, 400, 30, 180, 22)
$btnI2.TextFrame.Characters().Text = "Corriger tous incoherents"
$btnI2.OnAction = "CorrigerTousIncoherents"
$btnI3 = $wsInc.Shapes.AddFormControl($xlButtonControl, 590, 5, 170, 22)
$btnI3.TextFrame.Characters().Text = "Annuler derniere modif"
$btnI3.OnAction = "AnnulerDerniereModif"

# ===== ONGLET GROUPES =====
$hdrG = @("Code Famille","Nom du groupe","Code SAP","Nb articles")
Set-Headers $wsGroupes 1 1 $hdrG 0x8B4513 0xFFFFFF
$wsGroupes.Columns("A:A").ColumnWidth = 12
$wsGroupes.Columns("B:B").ColumnWidth = 35
$wsGroupes.Columns("C:C").ColumnWidth = 10
$wsGroupes.Columns("D:D").ColumnWidth = 12

# ===== ONGLET LISTES =====
$hdrL = @("Filtre","#","Nom de la liste","Base #","Facteur")
Set-Headers $wsListes 1 1 $hdrL 0x003366 0xFFFFFF
$wsListes.Columns("A:A").ColumnWidth = 6
$wsListes.Columns("B:B").ColumnWidth = 6
$wsListes.Columns("C:C").ColumnWidth = 35
$wsListes.Columns("D:D").ColumnWidth = 8
$wsListes.Columns("E:E").ColumnWidth = 10

$wsFact.Activate()
$wsFact.Cells(6,1).Select()

# ========== INJECTION VBA ==========
Write-Host "Injection du code VBA..."

$vbaCode = @'
Option Explicit

Private mSapUser As String
Private mSapPass As String
Private Const LOG_PATH As String = "U:\GromecOutlook\GestionPrix.log"

Private Const NB_COLS As Long = 27
Private Const COL_KEY As Long = 40
Private Const COL_ORIG As Long = 41
Private Const ROW_HDR As Long = 5
Private Const LISTE_FOURN As Long = 2
Private Const LISTES_EXCLUES As String = "1,2,3,11"
Private Const LISTES_PROTEGEES As String = "1,2,3"
Private Const LISTES_EXCLUES_ART As String = "2,3,11"
Private Const PREFIXES_EXCLUS As String = "'MO-','OP-','SE-','GA-'"
Private Const COL_TMP As Long = 30
Private Const WHS_COUT As String = "10"

Private mErreurs As String
Private mSkipManuel As Long
Private mData As Variant
Private mOrdre As Variant
Private mProf As Variant
Private mPos As Object
Private mVu As Object
Private mEnfants As Object
Private mIdx As Object
Private mFacteur As Object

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

Private Function Filtre(wsName As String, colVal As Long, Optional marque As String = "X") As String
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(wsName)
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, colVal).End(xlUp).Row
    Dim r As Long, s As String
    For r = 2 To lr
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = marque Then
            If IsNumeric(ws.Cells(r, colVal).Value) Then
                If s <> "" Then s = s & ","
                s = s & CLng(ws.Cells(r, colVal).Value)
            End If
        End If
    Next r
    Filtre = s
End Function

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
    lr = wsL.Cells(wsL.Rows.Count, 2).End(xlUp).Row
    If lr > 1 Then wsL.Range(wsL.Cells(2, 1), wsL.Cells(lr, 5)).ClearContents

    ' Reference sur Facteurs (G-J)
    lr = wsF.Cells(wsF.Rows.Count, 7).End(xlUp).Row
    If lr > 5 Then wsF.Range(wsF.Cells(6, 7), wsF.Cells(lr, 10)).ClearContents

    Dim rsL As Object
    Set rsL = RunQuery(co, "SELECT ""ListNum"",""ListName"",""BASE_NUM"",""Factor"" FROM ""OPLN"" ORDER BY ""ListNum""")
    Dim cntL As Long: cntL = RC(rsL)
    For r = 1 To cntL
        wsL.Cells(1 + r, 2).Value = GF(rsL, "ListNum")
        wsL.Cells(1 + r, 3).Value = GF(rsL, "ListName")
        wsL.Cells(1 + r, 4).Value = GF(rsL, "BASE_NUM")
        wsL.Cells(1 + r, 5).Value = GF(rsL, "Factor")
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
              "- Remise Qte" & vbCrLf & _
              "- Recherche article" & vbCrLf & _
              "- Ventes a perte" & vbCrLf & _
              "- Prix incoherents" & vbCrLf & vbCrLf & _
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

    Dim wsC As Worksheet
    For Each wsC In Array(ThisWorkbook.Sheets("Recherche article"), ThisWorkbook.Sheets("Ventes a perte"))
        If wsC.AutoFilterMode Then wsC.AutoFilterMode = False
        Dim lr As Long: lr = wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row
        If lr > ROW_HDR Then
            wsC.Range(wsC.Cells(ROW_HDR + 1, 1), wsC.Cells(lr, COL_ORIG + 3)).ClearContents
            wsC.Range(wsC.Cells(ROW_HDR + 1, 1), wsC.Cells(lr, NB_COLS)).Interior.ColorIndex = xlNone
        End If
        wsC.Range("B2:B3").ClearContents
        wsC.Cells(4, 1).Value = ""
        wsC.Cells(1, 1).Value = ""
    Next wsC
    Set wsC = ThisWorkbook.Sheets("Prix incoherents")
    If wsC.AutoFilterMode Then wsC.AutoFilterMode = False
    lr = wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row
    If lr > ROW_HDR Then wsC.Range(wsC.Cells(ROW_HDR + 1, 1), wsC.Cells(lr, 11)).ClearContents
    wsC.Range("B2").ClearContents
    wsC.Cells(4, 1).Value = ""

    Application.ScreenUpdating = True
    MsgBox "Toutes les donnees ont ete effacees!", vbInformation
End Sub

' ==========================================
'  VENTES A PERTE / RECHERCHE ARTICLE
' ==========================================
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

    Dim arr() As Variant: ReDim arr(1 To n, 1 To COL_TMP + 3)
    Dim r As Long, prix As Double, cout As Double, dern As Double, q As Variant
    For r = 1 To n
        prix = Num(GF(rs, "Prix"))
        cout = Num(GF(rs, "Cout"))
        arr(r, 1) = src
        arr(r, 2) = Txt(GF(rs, "GrpNam"))
        arr(r, 3) = Txt(GF(rs, "ItemCode"))
        arr(r, 4) = Txt(GF(rs, "ItemName"))
        arr(r, 5) = GF(rs, "ListNum")
        arr(r, 6) = GF(rs, "LieA")
        arr(r, 7) = GF(rs, "Facteur")
        arr(r, 19) = Txt(GF(rs, "PrixNet"))
        arr(r, 12) = Txt(GF(rs, "ListName"))
        arr(r, 13) = Txt(GF(rs, "CardCode"))
        arr(r, 14) = Txt(GF(rs, "CardName"))
        arr(r, 15) = DateVal(GF(rs, "FromDate"))
        arr(r, 16) = DateVal(GF(rs, "ToDate"))
        q = GF(rs, "Qte")
        If IsNumeric(q) And Txt(q) <> "" Then arr(r, 17) = CDbl(q) Else arr(r, 17) = ""
        arr(r, 18) = Txt(GF(rs, "Devise"))
        arr(r, 9) = prix
        arr(r, COL_TMP) = cout
        arr(r, COL_TMP + 1) = Num(GF(rs, "DernAchat"))
        arr(r, COL_TMP + 2) = DateVal(GF(rs, "DernAchatDate"))
        arr(r, COL_TMP + 3) = Num(GF(rs, "PrixFourn"))
        q = GF(rs, "PrixBase")
        If IsNumeric(q) And Txt(q) <> "" Then arr(r, 8) = CDbl(q) Else arr(r, 8) = ""
        MN rs
        If r Mod 500 = 0 Then
            Application.StatusBar = src & ": " & r & " / " & n
            DoEvents
        End If
    Next r

    ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow + n - 1, COL_TMP + 3)).Value = arr
    nextRow = nextRow + n
End Function

Public Sub AnalyserVentesPerte()
    LancerAnalyse ThisWorkbook.Sheets("Ventes a perte"), False
End Sub

Public Sub RechercherArticleSilencieux()
    LancerAnalyse ThisWorkbook.Sheets("Recherche article"), True, True
End Sub

Public Sub RechercherArticle()
    LancerAnalyse ThisWorkbook.Sheets("Recherche article"), True
End Sub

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
    Dim Pct As Double: Pct = Val(Replace(Txt(ws.Range("B3").Value), ",", "."))
    If Pct < 0 Then Pct = 0
    Set mFacteur = Nothing
    Dim factVal As Double: factVal = 1 + Pct / 100
    Dim sFact As String: sFact = Trim(Str(factVal))
    Dim lst As String: lst = Filtre("Listes", 2)
    Dim lstN As String: lstN = Filtre("Listes", 2, "N")

    Dim msg As String
    msg = filtreTxt & vbCrLf & _
          "Profit min: " & Pct & " % sur cout" & vbCrLf & _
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

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lr > ROW_HDR Then
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, COL_ORIG + 3)).ClearContents
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, NB_COLS)).Interior.ColorIndex = xlNone
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, NB_COLS)).Font.Bold = False
        ws.Range(ws.Cells(ROW_HDR + 1, 1), ws.Cells(lr, NB_COLS)).IndentLevel = 0
    End If
    If parArticle Then
        ws.Range("C:D").EntireColumn.Hidden = False
        ws.Cells(ROW_HDR, 2).Value = "Groupe"
        ws.Cells(1, 1).Value = "RECHERCHE PAR ARTICLE - Prix de vente < Cout retenu"
        ws.Range("F2:G3,I2:J2").ClearContents
    End If

    Dim selItem As String, joinItem As String, wBase As String, wLst As String
    selItem = " b.""ItmsGrpNam"" AS ""GrpNam"", i.""ItemCode"", i.""ItemName"", IFNULL(w.""AvgPrice"", 0) AS ""Cout"", i.""LastPurPrc"" AS ""DernAchat"", i.""LastPurDat"" AS ""DernAchatDate"", IFNULL(f.""Price"", 0) AS ""PrixFourn"""
    joinItem = " JOIN ""OITM"" i ON i.""ItemCode"" = x.""ItemCode""" & _
               " JOIN ""OITB"" b ON b.""ItmsGrpCod"" = i.""ItmsGrpCod""" & _
               " LEFT JOIN ""OITW"" w ON w.""ItemCode"" = i.""ItemCode"" AND w.""WhsCode"" = '" & WHS_COUT & "'" & _
               " LEFT JOIN ""ITM1"" f ON f.""ItemCode"" = i.""ItemCode"" AND f.""PriceList"" = " & LISTE_FOURN
    Dim coutMax As String, condPrix As String
    coutMax = "GREATEST(IFNULL(w.""AvgPrice"", 0), IFNULL(i.""LastPurPrc"", 0), IFNULL(f.""Price"", 0))"
    If Not parArticle Then condPrix = " AND x.""Price"" < " & coutMax & " * " & sFact
    wBase = " AND " & coutMax & " > 0 AND i.""SellItem"" = 'Y' AND IFNULL(i.""frozenFor"", 'N') <> 'Y'" & _
            " AND UPPER(LEFT(i.""ItemCode"", 2)) NOT IN (" & PREFIXES_EXCLUS & ")"
    If gro <> "" Then wBase = wBase & " AND LEFT(b.""ItmsGrpNam"", 3) IN (" & gro & ")"
    If arts <> "" Then wBase = wBase & " AND i.""ItemCode"" IN (" & arts & ")"
    If lst <> "" Then wLst = " AND x.""PriceList"" IN (" & lst & ")"
    If lstN <> "" Then wLst = wLst & " AND x.""PriceList"" NOT IN (" & lstN & ")"
    Dim wLstSp As String, wLstQte As String
    If lst <> "" Then wLstSp = " AND x.""ListNum"" IN (" & lst & ")": wLstQte = " AND d.""ListNum"" IN (" & lst & ")"
    If lstN <> "" Then
        wLstSp = wLstSp & " AND x.""ListNum"" NOT IN (" & lstN & ")"
        wLstQte = wLstQte & " AND d.""ListNum"" NOT IN (" & lstN & ")"
    End If

    Dim sql As String, nextRow As Long
    Dim n1 As Long, n2 As Long, n3 As Long, n4 As Long
    nextRow = ROW_HDR + 1

    sql = "SELECT" & selItem & ", x.""PriceList"" AS ""ListNum"", x.""BasePLNum"" AS ""LieA"", x.""Factor"" AS ""Facteur"", x.""Ovrwritten"" AS ""PrixNet"", CASE WHEN x.""BasePLNum"" = -1 THEN i.""LastPurPrc"" WHEN x.""BasePLNum"" = -2 THEN i.""LstEvlPric""" & _
          " ELSE (SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = x.""ItemCode"" AND pb.""PriceList"" = x.""BasePLNum"") END AS ""PrixBase"", l.""ListName"", x.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""ITM1"" x" & joinItem & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = x.""PriceList""" & _
          " WHERE x.""Price"" > 0" & condPrix & _
          " AND x.""PriceList"" NOT IN (" & IIf(parArticle, LISTES_EXCLUES_ART, LISTES_EXCLUES) & ")" & wBase & wLst
    n1 = AjouterResultats(co, sql, "Liste de prix", ws, nextRow)

    sql = "SELECT" & selItem & ", x.""CardCode"", c.""CardName"", x.""ListNum"", l.""ListName"", x.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""OSPP"" x" & joinItem & _
          " LEFT JOIN ""OCRD"" c ON c.""CardCode"" = x.""CardCode""" & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = x.""ListNum""" & _
          " WHERE x.""Price"" > 0" & condPrix & wBase & wLstSp
    n2 = AjouterResultats(co, sql, "Prix special", ws, nextRow)

    sql = "SELECT" & selItem & ", x.""CardCode"", c.""CardName"", x.""ListNum"", l.""ListName"", x.""FromDate"", x.""ToDate""," & _
          " x.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""SPP1"" x" & joinItem & _
          " LEFT JOIN ""OCRD"" c ON c.""CardCode"" = x.""CardCode""" & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = x.""ListNum""" & _
          " WHERE x.""Price"" > 0" & condPrix & _
          " AND (x.""ToDate"" IS NULL OR x.""ToDate"" >= CURRENT_DATE)" & wBase & wLstSp
    n3 = AjouterResultats(co, sql, "Special periode", ws, nextRow)

    sql = "SELECT" & selItem & ", x.""CardCode"", c.""CardName"", d.""ListNum"", l.""ListName"", d.""FromDate"", d.""ToDate""," & _
          " x.""Amount"" AS ""Qte"", x.""Currency"" AS ""Devise"", x.""Price"" AS ""Prix""" & _
          " FROM ""SPP2"" x" & _
          " JOIN ""SPP1"" d ON d.""ItemCode"" = x.""ItemCode"" AND d.""CardCode"" = x.""CardCode"" AND d.""LINENUM"" = x.""SPP1LNum""" & _
          joinItem & _
          " LEFT JOIN ""OCRD"" c ON c.""CardCode"" = x.""CardCode""" & _
          " LEFT JOIN ""OPLN"" l ON l.""ListNum"" = d.""ListNum""" & _
          " WHERE x.""Price"" > 0" & condPrix & _
          " AND (d.""ToDate"" IS NULL OR d.""ToDate"" >= CURRENT_DATE)" & wBase & wLstQte
    n4 = AjouterResultats(co, sql, "Special quantite", ws, nextRow)

    Dim total As Long: total = n1 + n2 + n3 + n4
    Dim baseCout As String: baseCout = "Auto"
    If parArticle Then baseCout = Trim(CStr(ws.Range("I3").Value))
    If total > 0 Then total = FinaliserCouts(co, ws, ROW_HDR + 1, ROW_HDR + total, parArticle, baseCout)
    Dim lastRow As Long: lastRow = ROW_HDR + total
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
            OrdonnerArbre ws, ROW_HDR + 1, lastRow
        Else
            rng.Sort Key1:=ws.Cells(ROW_HDR, 25), Order1:=xlDescending, Header:=xlYes
        End If
        Dim r As Long, dv As String, nSous As Long, nMin As Long, nIncoh As Long
        For r = ROW_HDR + 1 To lastRow
            dv = Trim(CStr(ws.Cells(r, 18).Value))
            If CStr(ws.Cells(r, 25).Value) <> "" Then nMin = nMin + 1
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
        ws.Range(ws.Cells(ROW_HDR + 1, 15), ws.Cells(lastRow, 16)).NumberFormat = "yyyy-mm-dd"
        ws.Range(ws.Cells(ROW_HDR + 1, 23), ws.Cells(lastRow, 23)).NumberFormat = "yyyy-mm-dd"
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
        ws.Range(ws.Cells(1, COL_KEY), ws.Cells(1, COL_ORIG + 3)).EntireColumn.Hidden = True
        ws.Range(ws.Cells(ROW_HDR, 1), ws.Cells(lastRow, COL_ORIG + 3)).AutoFilter
    End If

    ws.Cells(4, 1).Value = IIf(parArticle, total & " prix (" & nMin & " sous profit min " & Pct & "%)", total & " prix sous cout +" & Pct & "%") & "  |  Listes: " & n1 & "  Speciaux: " & n2 & _
        "  Periodes: " & n3 & "  Quantites: " & n4 & "  |  A perte: " & nSous & "  |  Prix incoherents (violet): " & nIncoh & "  |  " & filtreTxt & _
        "  |  " & Format(Now, "yyyy-mm-dd hh:nn")
    ws.Cells(4, 1).Font.Bold = True

    WriteLog "Analyse: " & total & " lignes (" & filtreTxt & " lst=" & lst & ") en " & Format(Timer - t0, "0") & "s"

    Dim Fin As String
    Fin = IIf(parArticle, total & " prix affiches, " & nMin & " sous le profit min de " & Pct & "%", _
              total & " prix sous cout +" & Pct & "% trouves") & " en " & Format(Timer - t0, "0") & " s." & vbCrLf & _
          nSous & " a perte, prix < cout retenu (lignes rouges)."
    If mErreurs <> "" Then Fin = Fin & vbCrLf & vbCrLf & "Requetes en erreur (voir GestionPrix.log):" & mErreurs
    If Not silencieux Or mErreurs <> "" Then MsgBox Fin, IIf(mErreurs = "", vbInformation, vbExclamation), "Ventes a perte"
    GoTo CleanAVP
ErrAVP:
    MsgBox "Erreur: " & Err.Description, vbCritical
CleanAVP:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    ws.Activate
End Sub

Private Sub EnteteArticle(ws As Worksheet, r1 As Long, r2 As Long)
    Dim r As Long, a As String
    a = CStr(ws.Cells(r1, 3).Value)
    For r = r1 + 1 To r2
        If CStr(ws.Cells(r, 3).Value) <> a Then Exit Sub
    Next r
    ws.Cells(1, 1).Value = "ARTICLE " & a & "  -  " & CStr(ws.Cells(r1, 4).Value) & "   (Groupe " & CStr(ws.Cells(r1, 2).Value) & ")"
    ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2)).ClearContents
    ws.Cells(ROW_HDR, 2).Value = ""
    ws.Range("C:D").EntireColumn.Hidden = True
End Sub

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
    For Each ak In arts.keys
        racines = ""
        For i = 1 To n
            If CStr(mData(i, 3)) = ak And CStr(mData(i, 1)) = "Liste de prix" Then
                If EstRacine(i) Then racines = racines & IIf(racines = "", "", ",") & i
            End If
        Next i
        VisiterListe TrierParListe(racines), 0
        For i = 1 To n
            If CStr(mData(i, 3)) = ak And Not mVu(i) And CStr(mData(i, 1)) = "Liste de prix" Then Ajouter i, 0
        Next i
        For i = 1 To n
            If CStr(mData(i, 3)) = ak And Not mVu(i) Then Ajouter i, -1
        Next i
    Next ak

    Dim out() As Variant: ReDim out(1 To n, 1 To NB_COLS)
    Dim c As Long
    For i = 1 To n
        For c = 1 To NB_COLS
            out(i, c) = mData(mOrdre(i), c)
        Next c
    Next i
    ws.Range(ws.Cells(r1, 1), ws.Cells(r2, NB_COLS)).Value = out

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

Private Sub ColorerFamilles(ws As Worksheet, r1 As Long, r2 As Long)
    Dim r As Long, fam As Long
    For r = r1 To r2
        If CStr(ws.Cells(r, 1).Value) = "Liste de prix" Then
            If ws.Cells(r, 12).IndentLevel = 0 Then fam = fam + 1
            ws.Range(ws.Cells(r, 5), ws.Cells(r, 12)).Interior.Color = IIf(fam Mod 2 = 1, RGB(221, 235, 247), RGB(226, 239, 218))
        End If
    Next r
End Sub

Private Function FinaliserCouts(co As Object, ws As Worksheet, r1 As Long, r2 As Long, Optional garderTout As Boolean = False, Optional baseCout As String = "Auto") As Long
    If r2 < r1 Then Exit Function
    Dim n As Long: n = r2 - r1 + 1
    Dim data As Variant: data = ws.Range(ws.Cells(r1, 1), ws.Cells(r2, COL_TMP + 3)).Value
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    Dim dv As Object: Set dv = CreateObject("Scripting.Dictionary")
    Dim i As Long, j As Long, c As Long, lot As String, nb As Long, rs As Object, cnt As Long
    Dim Pct As Double: Pct = Val(Replace(Txt(ws.Range("B3").Value), ",", "."))
    If Pct < 0 Then Pct = 0
    Dim factVal As Double: factVal = 1 + Pct / 100

    For i = 1 To n
        If Not d.Exists(CStr(data(i, 3))) Then d.Add CStr(data(i, 3)), ""
    Next i
    Dim cles As Variant: cles = d.keys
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
            For j = 1 To cnt
                d(CStr(GF(rs, "ItemCode"))) = DateVal(GF(rs, "DF"))
                MN rs
            Next j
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
                For j = 1 To cnt
                    dv(CStr(GF(rs, "ItemCode"))) = Num(GF(rs, "Q"))
                    MN rs
                Next j
            End If
            On Error GoTo 0
            lot = "": nb = 0
            DoEvents
        End If
    Next i

    Dim out() As Variant: ReDim out(1 To n, 1 To COL_TMP + 3)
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
        Select Case baseCout
            Case "Moyen": If moy > 0 Then cout = moy: srcC = "Moyen": dC = ""
            Case "Achat": If ach > 0 Then cout = ach: srcC = "Achat": dC = dAch
            Case "Fourn.": If pf > 0 Then cout = pf: srcC = "Fourn.": dC = dPf
        End Select
        If garderTout And i = 1 Then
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
        If cout > 0 And prix > 0 And (garderTout Or prix < cout * factVal) Then
            k = k + 1
            For c = 1 To NB_COLS
                out(k, c) = data(i, c)
            Next c
            out(k, 21) = cout
            out(k, 22) = srcC
            If IsDate(dC) Then out(k, 23) = CDate(dC) Else out(k, 23) = ""
            out(k, 24) = Round(cout * factVal, 2)
            If prix < cout * factVal Then out(k, 25) = Round(cout * factVal - prix, 2) Else out(k, 25) = ""
            out(k, 10) = (prix - cout) / cout
            If prix < cout Then out(k, 26) = "OUI" Else out(k, 26) = ""
            If dv.Exists(CStr(data(i, 3))) Then out(k, 27) = dv(CStr(data(i, 3))) Else out(k, 27) = 0
        End If
    Next i

    ws.Range(ws.Cells(r1, 1), ws.Cells(r2, COL_TMP + 3)).ClearContents
    If k > 0 Then ws.Range(ws.Cells(r1, 1), ws.Cells(r1 + k - 1, COL_TMP + 3)).Value = out
    ws.Range(ws.Cells(r1, COL_TMP), ws.Cells(r2, COL_TMP + 3)).ClearContents
    FinaliserCouts = k
End Function

Public Sub AppliquerModifsArticle()
    AppliquerModifs ThisWorkbook.Sheets("Recherche article"), True
End Sub

Public Sub AppliquerModifsVentesPerte()
    AppliquerModifs ThisWorkbook.Sheets("Ventes a perte"), True
End Sub

Private Function EstIncoherent(ws As Worksheet, r As Long) As Boolean
    If CStr(ws.Cells(r, 1).Value) <> "Liste de prix" Then Exit Function
    If UCase(Trim(CStr(ws.Cells(r, 19).Value))) <> "N" Then Exit Function
    Dim b As Double, f As Double, p As Double
    b = Num(ws.Cells(r, 8).Value2): f = Num(ws.Cells(r, 7).Value2): p = Num(ws.Cells(r, 9).Value2)
    If b <= 0 Or f <= 0 Then Exit Function
    EstIncoherent = Abs(p - Round(b * f, 2)) > 0.005
End Function

Private Function MarquerIncoherents(ws As Worksheet, r1 As Long, r2 As Long) As Long
    Dim r As Long
    For r = r1 To r2
        If EstIncoherent(ws, r) Then
            ws.Cells(r, 9).Interior.Color = RGB(204, 153, 255)
            MarquerIncoherents = MarquerIncoherents + 1
        End If
    Next r
End Function

Private Function BaseIncSQL() As String
    BaseIncSQL = "(CASE WHEN x.""BasePLNum"" = -1 THEN (SELECT o.""LastPurPrc"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
        " WHEN x.""BasePLNum"" = -2 THEN (SELECT o.""LstEvlPric"" FROM ""OITM"" o WHERE o.""ItemCode"" = x.""ItemCode"")" & _
        " ELSE (SELECT pb.""Price"" FROM ""ITM1"" pb WHERE pb.""ItemCode"" = x.""ItemCode"" AND pb.""PriceList"" = x.""BasePLNum"") END)"
End Function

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
    co.Disconnect: Set co = Nothing
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    ws.Activate
End Sub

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
    co.Disconnect: Set co = Nothing
    On Error GoTo 0
    Application.StatusBar = False

    MsgBox (total - nLiees) & " prix corriges + " & nLiees & " liste(s) liee(s) recalculee(s), en " & Format(Timer - t0, "0") & " s." & _
        IIf(msgErr <> "", vbCrLf & vbCrLf & "Erreur: " & msgErr, "") & vbCrLf & vbCrLf & _
        "Bouton 'Annuler derniere modif' pour revenir en arriere.", IIf(msgErr = "", vbInformation, vbExclamation), "Corriger prix incoherents"
    ChercherIncoherentsInterne True
End Sub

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
        For Each k In vague.keys
            If Not vus.Exists(k) Then vus.Add k, True
        Next k
        keys = vague.keys
        lot = "": nb = 0
        For i = 0 To vague.Count - 1
            If lot <> "" Then lot = lot & ","
            lot = lot & "'" & Replace(CStr(keys(i)), "'", "''") & "'"
            nb = nb + 1
            If nb = 300 Or i = vague.Count - 1 Then
                Application.StatusBar = "Correction en masse - vague " & numVague & " (" & (i + 1) & "/" & vague.Count & ")"
                Dim w As String: w = " WHERE x.""ItemCode"" || '|' || TO_VARCHAR(x.""PriceList"") IN (" & lot & ")" & condLigne
                Set rs = RunQuery(co, "SELECT x.""ItemCode"", x.""PriceList"", x.""BasePLNum"", x.""Factor"", IFNULL(x.""Ovrwritten"", 'N') AS ""Ovr"", x.""Price"" FROM ""ITM1"" x" & w)
                n = RC(rs)
                For r = 1 To n
                    fU.WriteLine CStr(GF(rs, "ItemCode")) & vbTab & CLng(Num(GF(rs, "PriceList"))) & vbTab & CLng(Num(GF(rs, "BasePLNum"))) & vbTab & _
                        Trim(Str(Num(GF(rs, "Factor")))) & vbTab & CStr(GF(rs, "Ovr")) & vbTab & Trim(Str(Num(GF(rs, "Price"))))
                    MN rs
                Next r
                If n > 0 Then RunQuery co, "UPDATE ""ITM1"" AS x SET ""Price"" = ROUND(" & BaseIncSQL() & " * x.""Factor"", 2)" & w
                total = total + n
                If numVague > 1 Then nLiees = nLiees + n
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

Public Sub CopierStructure()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Recherche article")
    Dim cibles As String: cibles = ArticlesSaisis(ws.Range("B2").Value)
    If cibles = "" Then MsgBox "Entrer le(s) article(s) cible(s) en B2.", vbExclamation: Exit Sub
    Dim src As String: src = Trim(InputBox("Copier les % de profit DE quel article (modele) ?" & vbCrLf & vbCrLf & _
        "Vers: " & Replace(cibles, "'", ""), "Copier structure de prix"))
    If src = "" Then Exit Sub
    If InStr("," & Replace(cibles, "'", "") & ",", "," & src & ",") > 0 Then MsgBox "Le modele ne peut pas etre aussi une cible.", vbExclamation: Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub
    On Error GoTo ErrCS

    Dim coutM As Double, srcM As String: coutM = CoutRetenuArticle(co, src, srcM)
    If coutM <= 0 Then MsgBox "Cout retenu du modele " & src & " introuvable.", vbExclamation: GoTo FinCS

    Dim rs As Object, n As Long, i As Long, j As Long, k As Long
    Set rs = RunQuery(co, "SELECT ""PriceList"", ""Price"", ""BasePLNum"", ""Factor"", IFNULL(""Ovrwritten"", 'N') AS ""Ovr"" FROM ""ITM1""" & _
        " WHERE ""ItemCode"" = '" & Replace(src, "'", "''") & "' AND ""Price"" > 0" & _
        " AND ""PriceList"" NOT IN (" & LISTES_PROTEGEES & ")")
    n = RC(rs)
    If n = 0 Then MsgBox "Article modele " & src & " introuvable ou sans prix.", vbExclamation: GoTo FinCS
    Dim L() As Long, Bs() As Long, Pct() As Double, net() As Boolean, fait() As Boolean
    ReDim L(1 To n): ReDim Bs(1 To n): ReDim Pct(1 To n): ReDim net(1 To n): ReDim fait(1 To n)
    For i = 1 To n
        L(i) = CLng(GF(rs, "PriceList")): Bs(i) = CLng(Num(GF(rs, "BasePLNum")))
        Pct(i) = Num(GF(rs, "Price")) / coutM - 1
        net(i) = (CStr(GF(rs, "Ovr")) = "Y" Or Bs(i) = 0 Or Num(GF(rs, "Factor")) <= 0 Or Bs(i) = L(i))
        MN rs
    Next i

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
              vbYesNo + vbQuestion, "Copier structure de prix") <> vbYes Then GoTo FinCS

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
            Set prixL = CreateObject("Scripting.Dictionary")
            For k = 1 To nO
                i = ordre(k)
                Application.StatusBar = "Copie vers " & c & " - liste " & L(i)
                prixC = Application.WorksheetFunction.Round(coutC(j) * (1 + Pct(i)), 2)
                sql = ""
                If net(i) Then
                    sql = "UPDATE ""ITM1"" SET ""BasePLNum"" = 0, ""Factor"" = 0, ""Ovrwritten"" = 'Y', ""Price"" = " & Trim(Str(prixC)) & _
                          " WHERE ""ItemCode"" = '" & a & "' AND ""PriceList"" = " & L(i)
                Else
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
                    On Error GoTo ErrCS
                End If
            Next k
            For k = 1 To nO
                On Error Resume Next
                nCasc = nCasc + Cascade(co, fU, CStr(c), L(ordre(k)))
                Err.Clear
                On Error GoTo ErrCS
            Next k
            WriteLog "COPIE % PROFIT " & src & " -> " & c & " (" & nO & " listes, cout cible " & coutC(j) & ")"
        End If
    Next j
    fU.Close

    MsgBox ok & " prix copies (meme % de profit que " & src & ")." & IIf(ko <> "", vbCrLf & vbCrLf & "Erreurs:" & ko, "") & vbCrLf & vbCrLf & _
        "Bouton 'Annuler derniere modif' pour revenir en arriere.", IIf(ko = "", vbInformation, vbExclamation), "Copier structure de prix"
    GoTo FinCS
ErrCS:
    MsgBox "Erreur: " & Err.Description, vbCritical
FinCS:
    On Error Resume Next
    co.Disconnect: Set co = Nothing
    Application.StatusBar = False
    On Error GoTo 0
    LancerAnalyse ws, True, True
End Sub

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
    co.Disconnect: Set co = Nothing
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
    ReDim ops(1 To 8, 1 To lastRow)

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

            If CStr(ws.Cells(r, 1).Value) <> "Liste de prix" Then
                ignores = ignores + 1
            Else
                art = CStr(ws.Cells(r, 3).Value)
                liste = CLng(ws.Cells(r, 5).Value)
                lie = ws.Cells(r, 6).Value
                fac = ws.Cells(r, 7).Value
                pn = UCase(Trim(CStr(ws.Cells(r, 19).Value)))
                pv = ws.Cells(r, 9).Value
                pctI = ws.Cells(r, 11).Value2
                avecPct = False
                If IsNumeric(pctI) And Trim(CStr(pctI)) <> "" Then
                    If Different(ws.Cells(r, 6).Value2, ws.Cells(r, COL_ORIG).Value2) Or Not IsNumeric(fac) Or Trim(CStr(fac)) = "" Then
                        avecPct = True
                    ElseIf CDbl(fac) <= 0 Then
                        avecPct = True
                    End If
                End If
                If avecPct Then fac = 1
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
                ElseIf Different(ws.Cells(r, 9).Value2, ws.Cells(r, COL_ORIG + 3).Value2) Then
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
    If nb = 0 Then
        MsgBox "Aucune modification detectee dans F-G-I-S (lignes 'Liste de prix')." & _
            IIf(ignores > 0, vbCrLf & ignores & " modif(s) sur prix speciaux ignoree(s).", ""), vbInformation
        Exit Sub
    End If
    If nb > 25 Then resumeTxt = resumeTxt & vbCrLf & "... et " & (nb - 25) & " autres"
    If MsgBox(nb & " prix a modifier dans SAP:" & resumeTxt & vbCrLf & vbCrLf & _
              "Prix Net N = prix recalcule (prix liste de base x facteur)." & vbCrLf & _
              "Prix Net Y = Lie a 0, Facteur 0, prix = colonne I." & _
              IIf(ignores > 0, vbCrLf & ignores & " modif(s) sur prix speciaux ignoree(s).", "") & vbCrLf & vbCrLf & _
              "CONFIRMER?", vbYesNo + vbQuestion, "Modifier SAP") <> vbYes Then Exit Sub

    Application.StatusBar = "Connexion SAP..."
    Dim co As Object: Set co = ConnectSAP()
    If co Is Nothing Then Application.StatusBar = False: Exit Sub

    Dim nDec As Long: nDec = 2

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
            ko = ko & vbCrLf & ops(1, k) & " liste " & ops(2, k) & ": sauvegarde impossible (" & Err.Description & "), non modifie"
            Err.Clear
            GoTo LigneSuivante
        End If
        If ops(5, k) = "N" Then
            Set rsU = RunQuery(co, "SELECT " & PrixBaseSQL(CLng(ops(3, k))) & " AS ""PB"" FROM ""ITM1"" T0" & _
                " WHERE T0.""ItemCode"" = '" & Replace(ops(1, k), "'", "''") & "' AND T0.""PriceList"" = " & ops(2, k))
            If Num(GF(rsU, "PB")) <= 0 Then
                ko = ko & vbCrLf & ops(1, k) & " liste " & ops(2, k) & ": prix de base (lie a " & ops(3, k) & ") = 0, non modifie"
                Err.Clear
                GoTo LigneSuivante
            End If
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
    fU.Close

    On Error Resume Next
    co.Disconnect: Set co = Nothing
    On Error GoTo 0
    Application.StatusBar = False

    MsgBox ok & " prix modifies dans SAP." & vbCrLf & _
        IIf(avecCascade, nCasc & " liste(s) liee(s) : prix recalcule (Lie a et facteur inchanges).", "Seule la liste de chaque ligne a ete modifiee (listes liees non touchees).") & _
        IIf(mSkipManuel > 0, vbCrLf & mSkipManuel & " liste(s) liee(s) en prix manuel non touchee(s).", "") & _
        IIf(ko <> "", vbCrLf & vbCrLf & "Erreurs:" & ko, "") & vbCrLf & vbCrLf & _
        "Bouton 'Annuler derniere modif' pour revenir en arriere.", _
        IIf(ko = "", vbInformation, vbExclamation), "Modifier SAP"

    LancerAnalyse ws, (ws.Name = "Recherche article"), True
End Sub

Private Function CleLigne(ws As Worksheet, r As Long) As String
    CleLigne = CStr(ws.Cells(r, 1).Value) & "|" & CStr(ws.Cells(r, 3).Value) & "|" & _
               CStr(ws.Cells(r, 5).Value) & "|" & CStr(ws.Cells(r, 13).Value)
End Function

Private Function Different(a As Variant, b As Variant) As Boolean
    If IsNumeric(a) And IsNumeric(b) And Trim(CStr(a)) <> "" And Trim(CStr(b)) <> "" Then
        Different = Abs(CDbl(a) - CDbl(b)) > 0.000001
    Else
        Different = UCase(Trim(CStr(a))) <> UCase(Trim(CStr(b)))
    End If
End Function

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

Private Function UndoPath() As String
    UndoPath = "U:\GromecOutlook\GestionPrix_annuler_" & Environ("USERNAME") & ".txt"
End Function

Private Sub SauverAncien(co As Object, fU As Object, art As String, liste As Long)
    Dim rs As Object
    Set rs = RunQuery(co, "SELECT ""BasePLNum"", ""Factor"", IFNULL(""Ovrwritten"", 'N') AS ""Ovr"", ""Price"" FROM ""ITM1""" & _
        " WHERE ""ItemCode"" = '" & Replace(art, "'", "''") & "' AND ""PriceList"" = " & liste)
    If RC(rs) > 0 Then
        fU.WriteLine art & vbTab & liste & vbTab & CLng(Num(GF(rs, "BasePLNum"))) & vbTab & _
            Trim(Str(Num(GF(rs, "Factor")))) & vbTab & Txt(GF(rs, "Ovr")) & vbTab & Trim(Str(Num(GF(rs, "Price"))))
    End If
End Sub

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

    Dim i As Long, c() As String, ok As Long, ko As String
    For i = n To 1 Step -1
        c = Split(lignes(i), vbTab)
        Application.StatusBar = "Restauration " & (n - i + 1) & "/" & n
        On Error Resume Next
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
        On Error GoTo 0
    Next i

    On Error Resume Next
    co.Disconnect: Set co = Nothing
    If fso.FileExists(p & ".annule") Then fso.DeleteFile p & ".annule"
    fso.MoveFile p, p & ".annule"
    On Error GoTo 0
    Application.StatusBar = False

    MsgBox ok & " prix restaures." & IIf(ko <> "", vbCrLf & vbCrLf & "Erreurs:" & ko, ""), _
        IIf(ko = "", vbInformation, vbExclamation), "Annuler derniere modif"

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

# Inject Worksheet_Change into Recherche article and Ventes a perte
$vpSheetChangeCode = @'
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim zone As Range, c As Range, r As Long
    If Me.Name = "Recherche article" And Not Application.Intersect(Target, Me.Range("B2")) Is Nothing Then
        If Trim(CStr(Me.Range("B2").Value)) <> "" Then Application.Run "RechercherArticleSilencieux"
        Exit Sub
    End If
    If Me.Name = "Recherche article" And Not Application.Intersect(Target, Me.Range("I3")) Is Nothing Then
        If Trim(CStr(Me.Range("B2").Value)) <> "" Then Application.Run "RechercherArticleSilencieux"
        Exit Sub
    End If
    Dim cout As Double, base As Double, pctV As Double
    On Error GoTo Fin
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
                            Me.Cells(r, 7).Value = Round(cout * (1 + CDbl(c.Value2) / 100) / base, 2)
                        Else
                            Application.StatusBar = "Ligne " & r & ": facteur calcule a l'application (verifier 'Lie a' en F)."
                        End If
                    End If
                End If
            Next c
        End If
    End If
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
                        Me.Cells(r, 9).Value = Round(cout / (1 - pctV / 100), 2)
                        If UCase(Trim(CStr(Me.Cells(r, 19).Value2))) <> "Y" Then Me.Cells(r, 19).Value = "Y"
                    End If
                End If
            Next c
        End If
    End If
    Set zone = Application.Intersect(Target, Me.Range("G6:G100000"))
    If Not zone Is Nothing Then
        If zone.Cells.Count <= 5000 Then
            For Each c In zone.Cells
                r = c.Row
                If Trim(CStr(Me.Cells(r, 3).Value)) <> "" And CStr(Me.Cells(r, 1).Value) = "Liste de prix" _
                   And IsNumeric(c.Value2) And Trim(CStr(c.Value2)) <> "" Then
                    If CDbl(c.Value2) > 0 And UCase(Trim(CStr(Me.Cells(r, 19).Value2))) = "Y" Then Me.Cells(r, 19).Value = "N"
                End If
            Next c
        End If
    End If
    Set zone = Application.Intersect(Target, Me.Range("F6:G100000,I6:I100000,S6:S100000"))
    If zone Is Nothing Then Exit Sub
    If zone.Cells.Count > 5000 Then Exit Sub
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
Fin:
End Sub
'@

foreach ($wsName in @("Recherche article", "Ventes a perte")) {
    try {
        $wsTarget = $wb.Sheets.Item($wsName)
        $codeName = $wsTarget.CodeName
        $vbComp = $wb.VBProject.VBComponents.Item($codeName)
        $vbComp.CodeModule.AddFromString($vpSheetChangeCode)
        Write-Host "Worksheet_Change injecte dans $wsName ($codeName)!"
    } catch {
        Write-Host "Note: Worksheet_Change non injecte dans ${wsName}: $($_.Exception.Message)"
    }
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
Write-Host "    --- Ventes a perte ---"
Write-Host "    - RechercherArticle     : Recherche par article(s)"
Write-Host "    - AnalyserVentesPerte   : Analyse ventes a perte par groupe"
Write-Host "    - AppliquerModifsArticle: Applique les modifs (Recherche article)"
Write-Host "    - AppliquerModifsVentesPerte: Applique les modifs (Ventes a perte)"
Write-Host "    - CopierStructure       : Copie % profit d'un article modele"
Write-Host "    - ChercherIncoherents   : Cherche prix incoherents dans SAP"
Write-Host "    - CorrigerTousIncoherents: Corrige tous les prix incoherents"
Write-Host "    - CorrigerIncoherentsArticle: Corrige incoherents (Recherche)"
Write-Host "    - CorrigerIncoherentsVentesPerte: Corrige incoherents (Ventes)"
Write-Host "    - AnnulerDerniereModif  : Annule la derniere modification SAP"
Write-Host "====================================="
