Attribute VB_Name = "Calibration"

Option Explicit

' ============================================================
' Module : Calibration
' Objectif : estimer les parametres du modele a partir des
'            clotures historiques du S&P 500
'            (volatilite, drift, asymetrie, kurtosis, nu de Student)
' ============================================================

Sub Calibrer_Modele()

    Dim wsD As Worksheet, wsCal As Worksheet, wsS As Worksheet
    Dim derniereLigne As Long, n As Long, i As Long, k As Long, ligne As Long
    Dim premiereLigne As Long, derniereLignePeriode As Long
    Dim nbSeances As Long
    Dim dateDebut As Date, dateFin As Date
    Dim prix As Variant
    Dim rend() As Double
    Dim plage As Range
    Dim moyJour As Double, ecartJour As Double
    Dim sigmaAn As Double, muAn As Double
    Dim asym As Double, kurt As Double, nu As Long
    Dim pire As Double, meilleur As Double
    Dim prixMax As Double, dd As Double, ddMax As Double

    Set wsD = ThisWorkbook.Sheets(F_DONNEES)
    Set wsCal = ThisWorkbook.Sheets(F_CALIB)
    Set wsS = ThisWorkbook.Sheets(F_SIMU)

    ' Derniere ligne remplie de la colonne des clotures (B)
    derniereLigne = wsD.Cells(wsD.Rows.Count, 2).End(xlUp).Row
    If derniereLigne < 30 Then
        MsgBox "Pas assez de donnees dans la feuille " & F_DONNEES & ".", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' --- 1) Lecture des dates selectionnees ---
    dateDebut = wsCal.Range("B7").Value
    dateFin = wsCal.Range("F7").Value

    If dateDebut > dateFin Then
        MsgBox "La date de debut doit etre avant la date de fin.", vbExclamation
        GoTo Fin
    End If

    ' Recherche des lignes correspondant a la periode
    premiereLigne = 0
    derniereLignePeriode = 0
    nbSeances = 0

    For i = 2 To derniereLigne
        If IsDate(wsD.Cells(i, 1).Value) Then
            If wsD.Cells(i, 1).Value >= dateDebut And _
               wsD.Cells(i, 1).Value <= dateFin Then

                If premiereLigne = 0 Then premiereLigne = i
                derniereLignePeriode = i
                nbSeances = nbSeances + 1
            End If
        End If
    Next i

    If premiereLigne = 0 Then
        MsgBox "Aucune donnee disponible sur cette periode.", vbExclamation
        GoTo Fin
    End If

    ' --- 2) Rendements logarithmiques : r(t) = ln(S(t) / S(t-1)) ---
    prix = wsD.Range("B2:B" & derniereLigne).Value
    n = derniereLigne - 2
    ReDim rend(1 To n, 1 To 1)

    For i = 1 To n
        rend(i, 1) = Log(prix(i + 1, 1) / prix(i, 1))
    Next i

    wsD.Range("D2").ClearContents
    wsD.Range("D3").Resize(n, 1).Value = rend
    wsD.Range("D3").Resize(n, 1).NumberFormat = "0.00%"

    ' Selection des rendements correspondant aux dates choisies
    If premiereLigne < 3 Then premiereLigne = 3

    Set plage = wsD.Range("D" & premiereLigne & ":D" & derniereLignePeriode)

    n = WorksheetFunction.Count(plage)

    If n < 30 Then
        MsgBox "Pas assez de rendements sur cette periode.", vbExclamation
        GoTo Fin
    End If

    ' --- 3) Statistiques avec les fonctions Excel ---
    moyJour = WorksheetFunction.Average(plage)
    ecartJour = WorksheetFunction.StDev_S(plage)
    asym = WorksheetFunction.Skew(plage)
    kurt = WorksheetFunction.kurt(plage)
    pire = WorksheetFunction.Min(plage)
    meilleur = WorksheetFunction.Max(plage)

    ' Annualisation (modele de Black-Scholes : E[r] = (mu - sigma^2/2) dt)
    sigmaAn = ecartJour * Sqr(JOURS_AN)
    muAn = moyJour * JOURS_AN + sigmaAn ^ 2 / 2

    ' Degres de liberte de la Student : kurtosis excedentaire = 6 / (nu - 4)
    '  => nu = 4 + 6 / kurtosis
    If kurt > 0 Then
        nu = Round(4 + 6 / kurt, 0)
    Else
        nu = 30
    End If

    If nu < 3 Then nu = 3
    If nu > 30 Then nu = 30

    ' --- 4) Drawdown maximal sur la periode selectionnee ---
    prixMax = wsD.Cells(premiereLigne, 2).Value
    ddMax = 0

    For i = premiereLigne To derniereLignePeriode
        If wsD.Cells(i, 2).Value > prixMax Then
            prixMax = wsD.Cells(i, 2).Value
        End If

        dd = 1 - wsD.Cells(i, 2).Value / prixMax

        If dd > ddMax Then ddMax = dd
    Next i

    ' --- 5) Affichage dans la feuille Calibration ---

    ' Nombre de seances et dates des donnees disponibles
    wsCal.Range("J7").Value = nbSeances

    wsCal.Range("N7").Value = _
        Format(wsD.Range("A2").Value, "dd/mm/yyyy") & " au " & _
        Format(wsD.Cells(derniereLigne, 1).Value, "dd/mm/yyyy")

    ' Indicateurs principaux
    wsCal.Range("B10").Value = sigmaAn
    wsCal.Range("F10").Value = muAn
    wsCal.Range("J10").Value = moyJour
    wsCal.Range("N10").Value = ecartJour

    ' Format des indicateurs
    wsCal.Range("B10").NumberFormat = "0.00%"
    wsCal.Range("F10").NumberFormat = "0.00%"
    wsCal.Range("J10").NumberFormat = "0.00%"
    wsCal.Range("N10").NumberFormat = "0.00%"

    ' Couleurs vertes et rouges selon les rendements
    If muAn >= 0 Then
        wsCal.Range("F10").Font.Color = COUL_VERT
    Else
        wsCal.Range("F10").Font.Color = COUL_ROUGE
    End If

    If moyJour >= 0 Then
        wsCal.Range("J10").Font.Color = COUL_VERT
    Else
        wsCal.Range("J10").Font.Color = COUL_ROUGE
    End If

    ' Indicateurs secondaires
    wsCal.Range("B14").Value = kurt
    wsCal.Range("E14").Value = nu
    wsCal.Range("H14").Value = pire
    wsCal.Range("K14").Value = meilleur
    wsCal.Range("N14").Value = ddMax

    ' Apercu des 6 dernieres seances
    For k = 0 To 5
        ligne = derniereLignePeriode - 5 + k

        With wsCal
            .Cells(21 + k, 2).Value = wsD.Cells(ligne, 1).Value
            .Cells(21 + k, 2).NumberFormat = "dd/mm/yyyy"

            .Cells(21 + k, 3).Value = wsD.Cells(ligne, 2).Value
            .Cells(21 + k, 3).NumberFormat = "#,##0.00"

            .Cells(21 + k, 4).Value = wsD.Cells(ligne, 4).Value
            .Cells(21 + k, 4).NumberFormat = "+0.00%;-0.00%"

            .Range(.Cells(21 + k, 2), .Cells(21 + k, 3)).Font.Color = COUL_TEXTE

            If wsD.Cells(ligne, 4).Value >= 0 Then
                .Cells(21 + k, 4).Font.Color = COUL_VERT
            Else
                .Cells(21 + k, 4).Font.Color = COUL_ROUGE
            End If
        End With
    Next k

    ' --- 6) Envoi des parametres au simulateur ---
    wsS.Range("C4").Value = wsD.Cells(derniereLignePeriode, 2).Value
    wsS.Range("F4").Value = sigmaAn
    wsS.Range("E21").Value = muAn
    wsS.Range("E22").Value = sigmaAn
    wsS.Range("E23").Value = nu

    Call GraphiqueHistorique(premiereLigne, derniereLignePeriode)

    Application.ScreenUpdating = True

    MsgBox "Calibration terminee sur " & n & " rendements." & vbNewLine & vbNewLine & _
           "Volatilite annualisee : " & Format(sigmaAn, "0.00%") & vbNewLine & _
           "Drift annualise : " & Format(muAn, "0.00%") & vbNewLine & _
           "Kurtosis excedentaire : " & Format(kurt, "0.00") & " -> nu = " & nu & vbNewLine & vbNewLine & _
           "Les parametres ont ete envoyes au simulateur.", vbInformation, "Calibration"

    Exit Sub

Fin:
    Application.ScreenUpdating = True

End Sub


' ------------------------------------------------------------
' Graphique de l'historique du S&P 500 (feuille Calibration)
' ------------------------------------------------------------
Sub GraphiqueHistorique(premiereLigne As Long, derniereLigne As Long)

    Dim wsD As Worksheet, wsCal As Worksheet
    Dim co As ChartObject, serie As Series
    Dim gauche As Double, haut As Double

    Set wsD = ThisWorkbook.Sheets(F_DONNEES)
    Set wsCal = ThisWorkbook.Sheets(F_CALIB)

    On Error Resume Next
    wsCal.ChartObjects("GraphHistorique").Delete
    On Error GoTo 0

    gauche = wsCal.Range("G18").Left
    haut = wsCal.Range("G18").Top

    Set co = wsCal.ChartObjects.Add(gauche, haut, _
                                    wsCal.Range("R18").Left - gauche - 8, _
                                    wsCal.Range("G35").Top - haut - 8)

    co.Name = "GraphHistorique"

    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop

        Set serie = .SeriesCollection.NewSeries
        serie.Name = "S&P 500"

        serie.XValues = wsD.Range("A" & premiereLigne & ":A" & derniereLigne)
        serie.Values = wsD.Range("B" & premiereLigne & ":B" & derniereLigne)

        .ChartType = xlLine
        .HasLegend = False

        serie.Format.Line.ForeColor.RGB = COUL_BLEU
        serie.Format.Line.Weight = 1.5

        .Axes(xlCategory).TickLabels.NumberFormat = "mm/yyyy"
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    End With

    Call StyleSombre(co.Chart, "Cloture quotidienne (points)")

End Sub


' ------------------------------------------------------------
' Import d'un fichier CSV telecharge sur Yahoo Finance (^GSPC)
' Colonnes attendues : Date,Open,High,Low,Close,Adj Close,Volume
' On lit le fichier comme du texte : cela evite les problemes de
' separateur decimal (point / virgule) selon la langue d'Excel.
' ------------------------------------------------------------
Sub Importer_CSV_Yahoo()

    Dim fichier As Variant
    Dim contenu As String, lignes() As String, champs() As String
    Dim colDate As Long, colOpen As Long, colClose As Long
    Dim i As Long, k As Long, nb As Long
    Dim donnees() As Variant, donneesFinales() As Variant
    Dim wsD As Worksheet
    Dim numFichier As Integer

    #If Mac Then
        fichier = Application.GetOpenFilename()
    #Else
        fichier = Application.GetOpenFilename("Fichiers CSV (*.csv), *.csv")
    #End If

    If VarType(fichier) = vbBoolean Then Exit Sub

    ' Lecture du fichier entier
    numFichier = FreeFile
    Open fichier For Input As #numFichier
    contenu = Input$(LOF(numFichier), numFichier)
    Close #numFichier

    lignes = Split(Replace(contenu, vbCr, ""), vbLf)

    ' Reperer les colonnes a partir de l'en-tete
    champs = Split(lignes(0), ",")
    colDate = -1: colOpen = -1: colClose = -1

    For k = 0 To UBound(champs)
        Select Case Trim(Replace(champs(k), """", ""))
            Case "Date": colDate = k
            Case "Open": colOpen = k
            Case "Close": colClose = k
        End Select
    Next k

    If colDate = -1 Or colClose = -1 Or colOpen = -1 Then
        MsgBox "Colonnes Date / Open / Close introuvables dans le fichier.", vbCritical
        Exit Sub
    End If

    ' Remplissage d'un tableau (Date, Cloture, Ouverture)
    ReDim donnees(1 To UBound(lignes), 1 To 3)
    nb = 0

    For i = 1 To UBound(lignes)
        If Trim(lignes(i)) <> "" Then
            champs = Split(Replace(lignes(i), """", ""), ",")

            If UBound(champs) >= colClose Then
                If champs(colClose) <> "null" And champs(colClose) <> "" Then
                    nb = nb + 1

                    donnees(nb, 1) = DateSerial(CInt(Left(champs(colDate), 4)), _
                                                CInt(Mid(champs(colDate), 6, 2)), _
                                                CInt(Mid(champs(colDate), 9, 2)))

                    donnees(nb, 2) = Val(champs(colClose))
                    donnees(nb, 3) = Val(champs(colOpen))
                End If
            End If
        End If
    Next i

    If nb < 30 Then
        MsgBox "Le fichier contient trop peu de lignes valides (" & nb & ").", vbExclamation
        Exit Sub
    End If

    ' Redimensionnement du tableau au nombre de lignes valide
    ReDim donneesFinales(1 To nb, 1 To 3)

    For i = 1 To nb
        For k = 1 To 3
            donneesFinales(i, k) = donnees(i, k)
        Next k
    Next i

    ' Ecriture dans la feuille de donnees
    Set wsD = ThisWorkbook.Sheets(F_DONNEES)

    wsD.Range("A2:D" & wsD.Rows.Count).ClearContents
    wsD.Range("A2").Resize(nb, 3).Value = donneesFinales

    wsD.Range("A2").Resize(nb, 1).NumberFormat = "dd/mm/yyyy"
    wsD.Range("B2").Resize(nb, 2).NumberFormat = "#,##0.00"

    MsgBox nb & " seances importees. La calibration va etre relancee.", vbInformation
    ThisWorkbook.Sheets(F_CALIB).Range("B7").Value = donneesFinales(1, 1)
    ThisWorkbook.Sheets(F_CALIB).Range("F7").Value = donneesFinales(nb, 1)
    Call Calibrer_Modele

End Sub


