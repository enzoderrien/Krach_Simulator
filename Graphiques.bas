Attribute VB_Name = "Graphiques"
Option Explicit

' ============================================================
' Module : Graphiques
' Objectif : preparer les donnees (feuille Calculs) puis creer
'            les graphiques du simulateur
' ============================================================

' ------------------------------------------------------------
' Remplit la feuille Calculs :
'   colonnes A a Y  : jour, percentiles 5/50/95 %, pire trajectoire,
'                     20 trajectoires d'exemple
'   colonnes AA a AC : histogramme des rendements a l'horizon
' ------------------------------------------------------------
Sub EcrireDonneesGraphiques(chemins() As Double, nbSim As Long, horizon As Long)

    Dim wsC As Worksheet
    Dim t As Long, i As Long, k As Long
    Dim tableau() As Variant
    Dim colonne() As Double
    Dim iPire As Long
    Dim rendFinal() As Double, compte() As Long
    Dim mini As Double, maxi As Double, largeurClasse As Double
    Dim moyenne As Double, ecart As Double, centre As Double

    Set wsC = ThisWorkbook.Sheets(F_CALCULS)
    wsC.Range("A2:AD" & wsC.Rows.Count).ClearContents

    ' --- Trajectoire qui finit le plus bas ---
    iPire = 1
    For i = 2 To nbSim
        If chemins(i, horizon) < chemins(iPire, horizon) Then iPire = i
    Next i

    ' --- Tableau des courbes (une ligne par jour) ---
    ReDim tableau(1 To horizon + 1, 1 To 5 + NB_TRAJ_GRAPHE)
    ReDim colonne(1 To nbSim)

    For t = 0 To horizon
        ' toutes les valeurs simulees du jour t
        For i = 1 To nbSim
            colonne(i) = chemins(i, t)
        Next i
        tableau(t + 1, 1) = t
        tableau(t + 1, 2) = WorksheetFunction.Percentile_Inc(colonne, 0.05)
        tableau(t + 1, 3) = WorksheetFunction.Percentile_Inc(colonne, 0.5)
        tableau(t + 1, 4) = WorksheetFunction.Percentile_Inc(colonne, 0.95)
        tableau(t + 1, 5) = chemins(iPire, t)
        For k = 1 To NB_TRAJ_GRAPHE
            tableau(t + 1, 5 + k) = chemins(k, t)
        Next k
    Next t

    wsC.Range("A2:E2").Value = Array("Jour", "Percentile 5 %", "Mediane", "Percentile 95 %", "Pire trajectoire")
    For k = 1 To NB_TRAJ_GRAPHE
        wsC.Cells(2, 5 + k).Value = "Trajectoire " & k
    Next k
    wsC.Range("A3").Resize(horizon + 1, 5 + NB_TRAJ_GRAPHE).Value = tableau

    ' --- Histogramme des rendements a l'horizon ---
    ReDim rendFinal(1 To nbSim)
    For i = 1 To nbSim
        rendFinal(i) = chemins(i, horizon) / chemins(i, 0) - 1
    Next i

    mini = WorksheetFunction.Min(rendFinal)
    maxi = WorksheetFunction.Max(rendFinal)
    largeurClasse = (maxi - mini) / NB_CLASSES
    moyenne = WorksheetFunction.Average(rendFinal)
    ecart = WorksheetFunction.StDev_S(rendFinal)

    ReDim compte(1 To NB_CLASSES)
    For i = 1 To nbSim
        k = Int((rendFinal(i) - mini) / largeurClasse) + 1
        If k > NB_CLASSES Then k = NB_CLASSES      ' le maximum tombe dans la derniere classe
        compte(k) = compte(k) + 1
    Next i

    wsC.Range("AA2:AC2").Value = Array("Centre de classe", "Frequence simulee", "Loi normale")
    For k = 1 To NB_CLASSES
        centre = mini + (k - 0.5) * largeurClasse
        wsC.Cells(2 + k, 27).Value = centre
        wsC.Cells(2 + k, 28).Value = compte(k)
        ' densite normale x nb de tirages x largeur de classe = effectif theorique
        wsC.Cells(2 + k, 29).Value = nbSim * largeurClasse * _
                                     WorksheetFunction.Norm_Dist(centre, moyenne, ecart, False)
    Next k
    wsC.Range("AA3").Resize(NB_CLASSES, 1).NumberFormat = "0%"

End Sub


' ------------------------------------------------------------
' Graphique des trajectoires (en haut a gauche du simulateur)
' ------------------------------------------------------------
Sub GraphiqueTrajectoires(horizon As Long)

    Dim ws As Worksheet, wsC As Worksheet
    Dim co As ChartObject, serie As Series
    Dim k As Long, derniereLigne As Long
    Dim gauche As Double, haut As Double
    Dim plageX As Range

    Set ws = ThisWorkbook.Sheets(F_SIMU)
    Set wsC = ThisWorkbook.Sheets(F_CALCULS)
    derniereLigne = horizon + 3
    Set plageX = wsC.Range("A3:A" & derniereLigne)

    On Error Resume Next
    ws.ChartObjects("GraphTrajectoires").Delete
    On Error GoTo 0

    gauche = ws.Range("H10").Left
    haut = ws.Range("H10").Top
    Set co = ws.ChartObjects.Add(gauche, haut, ws.Range("L10").Left - gauche - 4, ws.Range("H23").Top - haut)
    co.Name = "GraphTrajectoires"

    With co.Chart

        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop

        ' 20 trajectoires d'exemple (colonnes F a Y)
        For k = 1 To NB_TRAJ_GRAPHE
            Set serie = .SeriesCollection.NewSeries
            serie.Name = "Trajectoire " & k
            serie.XValues = plageX
            serie.Values = wsC.Range(wsC.Cells(3, 5 + k), wsC.Cells(derniereLigne, 5 + k))
        Next k

        ' Courbes de synthese (colonnes B a E)
        For k = 2 To 5
            Set serie = .SeriesCollection.NewSeries
            serie.Name = wsC.Cells(2, k).Value
            serie.XValues = plageX
            serie.Values = wsC.Range(wsC.Cells(3, k), wsC.Cells(derniereLigne, k))
        Next k

        .ChartType = xlLine

        ' Mise en forme des trajectoires d'exemple : fines et transparentes
        For k = 1 To NB_TRAJ_GRAPHE
            With .SeriesCollection(k).Format.Line
                .ForeColor.RGB = COUL_BLEU
                .Weight = 0.75
                .Transparency = 0.65
            End With
        Next k

        ' Percentiles 5 % et 95 % : pointilles gris
        With .SeriesCollection(NB_TRAJ_GRAPHE + 1).Format.Line
            .ForeColor.RGB = COUL_GRIS
            .Weight = 1.5
            .DashStyle = msoLineDash
        End With
        With .SeriesCollection(NB_TRAJ_GRAPHE + 3).Format.Line
            .ForeColor.RGB = COUL_GRIS
            .Weight = 1.5
            .DashStyle = msoLineDash
        End With
        ' Mediane : blanche
        With .SeriesCollection(NB_TRAJ_GRAPHE + 2).Format.Line
            .ForeColor.RGB = COUL_TEXTE
            .Weight = 2.25
        End With
        ' Pire trajectoire : rouge
        With .SeriesCollection(NB_TRAJ_GRAPHE + 4).Format.Line
            .ForeColor.RGB = COUL_ROUGE
            .Weight = 2.25
        End With

        ' Legende : on retire les 20 trajectoires d'exemple
        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
        For k = 1 To NB_TRAJ_GRAPHE
            .Legend.LegendEntries(1).Delete
        Next k

        ' Axes
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        .Axes(xlValue).MinimumScale = Int(WorksheetFunction.Min(wsC.Range("B3:Y" & derniereLigne)) * 0.95 / 100) * 100
        .Axes(xlCategory).TickLabelSpacing = WorksheetFunction.Max(1, horizon \ 6)
        .Axes(xlCategory).TickMarkSpacing = WorksheetFunction.Max(1, horizon \ 6)

    End With

    Call StyleSombre(co.Chart, "Trajectoires simulees - " & pModele & " (" & Format(pNbSim, "#,##0") & " tirages)")
End Sub


' ------------------------------------------------------------
' Histogramme des rendements simules + courbe de la loi normale
' ------------------------------------------------------------
Sub GraphiqueHistogramme()

    Dim ws As Worksheet, wsC As Worksheet
    Dim co As ChartObject, sHisto As Series, sNormale As Series
    Dim k As Long
    Dim gauche As Double, haut As Double

    Set ws = ThisWorkbook.Sheets(F_SIMU)
    Set wsC = ThisWorkbook.Sheets(F_CALCULS)

    On Error Resume Next
    ws.ChartObjects("GraphHistogramme").Delete
    On Error GoTo 0

    gauche = ws.Range("H24").Left
    haut = ws.Range("H24").Top
    Set co = ws.ChartObjects.Add(gauche, haut, ws.Range("L24").Left - gauche - 4, ws.Range("H36").Top - haut)
    co.Name = "GraphHistogramme"

    With co.Chart

        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop

        Set sHisto = .SeriesCollection.NewSeries
        sHisto.Name = "Rendements simulés"
        sHisto.XValues = wsC.Range("AA3").Resize(NB_CLASSES, 1)
        sHisto.Values = wsC.Range("AB3").Resize(NB_CLASSES, 1)

        Set sNormale = .SeriesCollection.NewSeries
        sNormale.Name = "Loi normale (meme moyenne, meme ecart-type)"
        sNormale.XValues = wsC.Range("AA3").Resize(NB_CLASSES, 1)
        sNormale.Values = wsC.Range("AC3").Resize(NB_CLASSES, 1)

        .ChartType = xlColumnClustered
        sNormale.ChartType = xlLine                 ' graphique combine barres + courbe
        .ChartGroups(1).GapWidth = 15

        sHisto.Format.Fill.ForeColor.RGB = COUL_BLEU
        sNormale.Format.Line.ForeColor.RGB = COUL_ORANGE
        sNormale.Format.Line.Weight = 2

        ' Les classes situees au-dela de la VaR 95 % sont colorees en rouge
        For k = 1 To NB_CLASSES
            If wsC.Cells(2 + k, 27).Value <= -gVaR95 Then
                sHisto.Points(k).Format.Fill.ForeColor.RGB = COUL_ROUGE
            End If
        Next k

        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
        .Axes(xlCategory).TickLabelSpacing = 3
        .Axes(xlCategory).TickLabels.NumberFormat = "0%"

    End With

    Call StyleSombre(co.Chart, "Rendement a " & pHorizon & " jours (rouge = au-dela de la VaR 95 %)")

End Sub


' ------------------------------------------------------------
' Theme sombre commun a tous les graphiques
' ------------------------------------------------------------
Sub StyleSombre(ch As Chart, titre As String)

    With ch
        .HasTitle = True
        .ChartTitle.Text = titre
        .ChartTitle.Font.Size = 10
        .ChartTitle.Font.Bold = True
        .ChartTitle.Font.Color = COUL_TEXTE

        .ChartArea.Format.Fill.ForeColor.RGB = COUL_CARTE
        .ChartArea.Format.Line.Visible = msoFalse
        .PlotArea.Format.Fill.Visible = msoFalse

        .Axes(xlValue).TickLabels.Font.Color = COUL_GRIS
        .Axes(xlCategory).TickLabels.Font.Color = COUL_GRIS
        .Axes(xlValue).HasMajorGridlines = True
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = COUL_BORD
        .Axes(xlCategory).Format.Line.ForeColor.RGB = COUL_BORD

        If .HasLegend Then
            .Legend.Font.Color = COUL_GRIS
            .Legend.Font.Size = 8
        End If
    End With

End Sub
