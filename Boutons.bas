Attribute VB_Name = "Boutons"
Option Explicit

' ============================================================
' Module : Boutons
' Objectif : creer les boutons, la barre de navigation et les
'            curseurs (barres de defilement) de chaque feuille.
'            A lancer UNE fois apres l'import des modules :
'            Developpeur > Macros > Installer_Interface > Executer
' ============================================================

Sub Installer_Interface()

    Dim wsA As Worksheet, wsS As Worksheet, wsC As Worksheet

    Set wsA = ThisWorkbook.Sheets(F_ACCUEIL)
    Set wsS = ThisWorkbook.Sheets(F_SIMU)
    Set wsC = ThisWorkbook.Sheets(F_CALIB)

    Application.ScreenUpdating = False

    ' Nettoyage des anciens boutons (on garde les graphiques)
    Call SupprimerFormes(wsA)
    Call SupprimerFormes(wsS)
    Call SupprimerFormes(wsC)

    ' ---------------- Accueil ----------------
    Call AjouterNavigation(wsA, "Accueil", "R")
    Call CreerBouton(wsA, "btn_lancer", "Lancer le simulateur  >", "Aller_Simulateur", "H11", "K11", COUL_BLEU, COUL_TEXTE, 12)
    ' ---------------- Simulateur ----------------
    Call AjouterNavigation(wsS, "Simulateur", "R")
    Call CreerBouton(wsS, "btn_simu", "Lancer la simulation", "Lancer_Simulation", "K4", "O4", COUL_BLEU)
    Call CreerBouton(wsS, "btn_reset", "RŽinitialiser", "Reinitialiser", "P4", "R4", COUL_CARTE)
    Call CreerBouton(wsS, "btn_pdf", "Exporter en PDF", "Exporter_PDF_Simulateur", "M34", "O35", COUL_ENTETE)
    
    ' Curseurs relies aux cellules cachees de la colonne AA
    Call AjouterCurseur(wsS, "sb_lambda", 9, "$AA$28", 0, 30, 1)
    Call AjouterCurseur(wsS, "sb_severite", 12, "$AA$31", 0, 40, 1)
    Call AjouterCurseur(wsS, "sb_horizon", 15, "$AA$34", 20, 504, 1)
    Call AjouterCurseur(wsS, "sb_nbsim", 18, "$AA$37", 100, 10000, 100)
    
    ' ---------------- Calibration ----------------
    Call AjouterNavigation(wsC, "Calibration", "R")
    Call CreerBouton(wsC, "btn_calib", "Lancer la calibration", "Calibrer_Modele", "M4", "O4", COUL_BLEU)
    Call CreerBouton(wsC, "btn_import", "Importer CSV Yahoo", "Importer_CSV_Yahoo", "P4", "R4", COUL_CARTE)

    Application.ScreenUpdating = True

   

End Sub


' ------------------------------------------------------------
' Supprime les boutons/curseurs d'une feuille (pas les graphiques)
' ------------------------------------------------------------
Sub SupprimerFormes(ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Type <> 3 Then
            ws.Shapes(i).Delete
        End If
    Next i
End Sub


' ------------------------------------------------------------
' Cree un bouton "arrondi" a une position donnee (en points)
' ------------------------------------------------------------
Function CreerBoutonXY(ws As Worksheet, nom As String, texte As String, macro As String, _
                       gauche As Double, haut As Double, largeur As Double, hauteur As Double, _
                       couleurFond As Long, couleurTexte As Long, taille As Single) As Shape

    Dim shp As Shape

    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, gauche, haut, largeur, hauteur)

    With shp
        .Name = nom
        .Fill.ForeColor.RGB = couleurFond
        .Line.Visible = msoFalse
        .OnAction = macro
        With .TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .MarginLeft = 2
            .MarginRight = 2
            .MarginTop = 0
            .MarginBottom = 0
            .TextRange.Text = texte
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .TextRange.Font.Size = taille
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = couleurTexte
        End With
    End With

    Set CreerBoutonXY = shp

End Function


' ------------------------------------------------------------
' Cree un bouton qui occupe la zone entre deux cellules
' ------------------------------------------------------------
Sub CreerBouton(ws As Worksheet, nom As String, texte As String, macro As String, _
                celluleDebut As String, celluleFin As String, couleurFond As Long, _
                Optional couleurTexte As Long = COUL_TEXTE, Optional taille As Single = 10)

    Dim zone As Range
    Set zone = ws.Range(celluleDebut & ":" & celluleFin)

    Call CreerBoutonXY(ws, nom, texte, macro, zone.Left + 2, zone.Top + 2, _
                       zone.Width - 4, zone.Height - 4, couleurFond, couleurTexte, taille)

End Sub

' ------------------------------------------------------------
' Barre de navigation en haut a droite de chaque feuille
' ------------------------------------------------------------
Sub AjouterNavigation(ws As Worksheet, pageActive As String, colonneFin As String)

    Dim pages As Variant, macros As Variant
    Dim k As Integer
    Dim droite As Double, gauche As Double, haut As Double
    Dim largeur As Double, hauteur As Double
    Dim couleur As Long

    pages = Array("Accueil", "Simulateur", "Calibration")
    macros = Array("Aller_Accueil", "Aller_Simulateur", "Aller_Calibration")

    largeur = 80
    hauteur = ws.Range("B2").Height - 12
    haut = ws.Range("B2").Top + 6
    droite = ws.Range(colonneFin & "2").Left + ws.Range(colonneFin & "2").Width

    For k = 0 To 2
        gauche = droite - (3 - k) * (largeur + 2)
        If pages(k) = pageActive Then
            couleur = COUL_BLEU
        Else
            couleur = COUL_CARTE
        End If
        Call CreerBoutonXY(ws, "nav_" & k, CStr(pages(k)), CStr(macros(k)), _
                           gauche, haut, largeur, hauteur, couleur, COUL_TEXTE, 9)
    Next k

End Sub


' ------------------------------------------------------------
' Curseur (barre de defilement) relie a une cellule
' ------------------------------------------------------------
Sub AjouterCurseur(ws As Worksheet, nom As String, ligne As Long, celluleLiee As String, _
                   mini As Long, maxi As Long, pas As Long)

    Dim zone As Range, shp As Shape
    Set zone = ws.Range("B" & ligne & ":F" & ligne)

    Set shp = ws.Shapes.AddFormControl(xlScrollBar, zone.Left + 8, zone.Top + 2, zone.Width - 16, zone.Height - 4)
    shp.Name = nom

    With shp.ControlFormat
        .Min = mini
        .Max = maxi
        .SmallChange = pas
        .LargeChange = pas * 10
        .LinkedCell = celluleLiee
    End With

End Sub


' ============================================================
' Navigation entre les feuilles
' ============================================================
Sub Aller_Accueil()
    ThisWorkbook.Sheets(F_ACCUEIL).Activate
End Sub

Sub Aller_Simulateur()
    ThisWorkbook.Sheets(F_SIMU).Activate
End Sub

Sub Aller_Calibration()
    ThisWorkbook.Sheets(F_CALIB).Activate
End Sub


Sub Voir_Donnees()
    ThisWorkbook.Sheets(F_DONNEES).Activate
End Sub


