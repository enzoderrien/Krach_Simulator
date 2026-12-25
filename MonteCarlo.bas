Attribute VB_Name = "MonteCarlo"
Option Explicit

' ============================================================
' Module : MonteCarlo
' Objectif : simuler des trajectoires du S&P 500 et mesurer la
'            resistance au krach (VaR, CVaR, drawdown, note)
'
' Modele (cours MC, Black-Scholes discretise + sauts de Merton) :
'   S(t+dt) = S(t) * exp( (mu - sigma^2/2) dt + sigma racine(dt) eps + J )
'   eps : loi normale N(0,1)  ou  Student-t reduite (queues epaisses)
'   J   : saut (krach) qui arrive avec la probabilite lambda * dt
' ============================================================

' --- Parametres lus sur la feuille Simulateur (variables globales) ---
Public pS0 As Double, pMu As Double, pSigma As Double
Public pNu As Long, pLambda As Double, pSeverite As Double, pSigmaSaut As Double
Public pHorizon As Long, pNbSim As Long, pModele As String

' --- Resultats de la derniere simulation (variables globales) ---
Public gVaR95 As Double, gVaR99 As Double
Public gCVaR95 As Double, gCVaR99 As Double
Public gVaR99_1j As Double
Public gProbaKrach As Double, gDDMoyen As Double, gDDMax As Double
Public gPrixMoyen As Double, gEcartTypePrix As Double
Public gPrixMedian As Double, gPrixPire As Double, gRendMoyen As Double
Public gProbaPerte As Double

' ============================================================
'  GENERATEURS ALEATOIRES
' ============================================================

' Loi normale N(0,1) par la methode de Box-Muller (cours MC)
Function TirageNormal() As Double
    Dim u1 As Double, u2 As Double
    Do
        u1 = Rnd
    Loop While u1 = 0              ' on evite Log(0)
    u2 = Rnd
    TirageNormal = Sqr(-2 * Log(u1)) * Cos(2 * PI * u2)
End Function


' Loi de Student a nu degres de liberte, REDUITE (variance = 1)
'   T = Z / racine(Khi2 / nu)   avec   Khi2 = somme de nu normales au carre
'   Var(T) = nu / (nu - 2)  ->  on multiplie par racine((nu - 2) / nu)
Function TirageStudent(nu As Long) As Double
    Dim z As Double, khi2 As Double
    Dim k As Long
    z = TirageNormal()
    khi2 = 0
    For k = 1 To nu
        khi2 = khi2 + TirageNormal() ^ 2
    Next k
    TirageStudent = z / Sqr(khi2 / nu) * Sqr((nu - 2) / nu)
End Function


' ============================================================
'  LECTURE DES PARAMETRES
' ============================================================
Function LireParametres() As Boolean

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(F_SIMU)
    LireParametres = False

    If Not IsNumeric(ws.Range("C4").Value) Or ws.Range("C4").Value <= 0 Then
        MsgBox "Prix initial du S&P 500 manquant." & vbNewLine & _
               "Lancez d'abord la calibration (feuille Calibration).", vbExclamation
        Exit Function
    End If

    If Not IsNumeric(ws.Range("E21").Value) Or Not IsNumeric(ws.Range("E22").Value) _
        Or Not IsNumeric(ws.Range("E23").Value) Or Not IsNumeric(ws.Range("E24").Value) Then
        MsgBox "Les parametres mu, sigma, nu et sigma des sauts doivent etre des nombres.", vbExclamation
        Exit Function
    End If

    pS0 = ws.Range("C4").Value
    pLambda = ws.Range("E8").Value
    pSeverite = ws.Range("E11").Value
    pHorizon = CLng(ws.Range("E14").Value)
    pNbSim = CLng(ws.Range("E17").Value)
    pModele = ws.Range("E20").Value
    pMu = ws.Range("E21").Value
    pSigma = ws.Range("E22").Value
    pNu = CLng(ws.Range("E23").Value)
    pSigmaSaut = ws.Range("E24").Value

    If pHorizon < 1 Or pNbSim < 1 Then
        MsgBox "Le nombre de simulations et l'horizon doivent etre au moins egaux a 1. Clique sur Reinitialiser.", vbExclamation
        Exit Function
    End If

    If pSigma <= 0 Then
        MsgBox "La volatilité doit etre strictement positive.", vbExclamation
        Exit Function
    End If
    If pNu < 3 Then
        pNu = 3
        ws.Range("E23").Value = 3
        MsgBox "nu doit etre >= 3 (variance finie) : nu a ete fixe a 3.", vbInformation
    End If

    LireParametres = True

End Function


' ============================================================
'  SIMULATION MONTE CARLO
' ============================================================
Sub SimulerMonteCarlo(modele As String, nbSim As Long, horizon As Long, _
                      chemins() As Double, drawdown() As Double, rend1j() As Double)

    Dim i As Long, t As Long
    Dim dt As Double, eps As Double, saut As Double, probaSaut As Double
    Dim prixMax As Double, dd As Double, ddMax As Double
    Dim avecStudent As Boolean, avecSauts As Boolean

    ' Quels ingredients pour ce modele ?
    avecStudent = (InStr(modele, "Student") > 0)
    avecSauts = (InStr(modele, "sauts") > 0)

    dt = 1 / JOURS_AN
    probaSaut = pLambda * dt          ' loi de Bernoulli (cours MC) pour l'arrivee d'un krach

    ReDim chemins(1 To nbSim, 0 To horizon)
    ReDim drawdown(1 To nbSim)
    ReDim rend1j(1 To nbSim)

    For i = 1 To nbSim

        chemins(i, 0) = pS0
        prixMax = pS0
        ddMax = 0

        For t = 1 To horizon

            ' 1) choc "normal" du marche
            If avecStudent Then
                eps = TirageStudent(pNu)
            Else
                eps = TirageNormal()
            End If

            ' 2) krach eventuel (saut de Merton)
            '    pas de compensation du drift : on veut un scenario de stress
            saut = 0
            If avecSauts Then
                If Rnd < probaSaut Then
                    saut = Log(1 + pSeverite) + pSigmaSaut * TirageNormal()
                End If
            End If

            ' 3) nouveau prix
            chemins(i, t) = chemins(i, t - 1) * _
                            Exp((pMu - 0.5 * pSigma ^ 2) * dt + pSigma * Sqr(dt) * eps + saut)

            ' 4) drawdown = baisse depuis le plus haut atteint
            If chemins(i, t) > prixMax Then prixMax = chemins(i, t)
            dd = 1 - chemins(i, t) / prixMax
            If dd > ddMax Then ddMax = dd

        Next t

        drawdown(i) = ddMax
        rend1j(i) = chemins(i, 1) / pS0 - 1

        ' Barre d'etat pour suivre l'avancement
        If i Mod 100 = 0 Then
            Application.StatusBar = modele & " : trajectoire " & i & " / " & nbSim
            DoEvents
        End If

    Next i

    Application.StatusBar = False

End Sub


' ============================================================
'  INDICATEURS DE RISQUE
' ============================================================
Sub CalculerIndicateurs(chemins() As Double, drawdown() As Double, rend1j() As Double, _
                        nbSim As Long, horizon As Long)

    Dim i As Long, nbKrach As Long
    Dim rendFinal() As Double, prixFinal() As Double
    Dim q5 As Double, q1 As Double

    ReDim rendFinal(1 To nbSim)
    ReDim prixFinal(1 To nbSim)

    For i = 1 To nbSim
        prixFinal(i) = chemins(i, horizon)
        rendFinal(i) = prixFinal(i) / chemins(i, 0) - 1
    Next i
    
    Dim nbPerte As Long
    nbPerte = 0
    For i = 1 To nbSim
        If rendFinal(i) < 0 Then nbPerte = nbPerte + 1
    Next i
    gProbaPerte = nbPerte / nbSim

    ' VaR = quantile des pertes (signe - : une VaR est une perte positive)
    q5 = WorksheetFunction.Percentile_Inc(rendFinal, 0.05)
    q1 = WorksheetFunction.Percentile_Inc(rendFinal, 0.01)
    gVaR95 = -q5
    gVaR99 = -q1

    ' CVaR (Expected Shortfall) = perte moyenne AU-DELA de la VaR
    gCVaR95 = -MoyenneQueue(rendFinal, q5)
    gCVaR99 = -MoyenneQueue(rendFinal, q1)

    ' VaR 99 % sur une seule seance (la ou les queues epaisses se voient le mieux)
    gVaR99_1j = -WorksheetFunction.Percentile_Inc(rend1j, 0.01)

    ' Krach = drawdown d'au moins 20 %
    nbKrach = 0
    For i = 1 To nbSim
        If drawdown(i) >= SEUIL_KRACH Then nbKrach = nbKrach + 1
    Next i
    gProbaKrach = nbKrach / nbSim
    gDDMoyen = WorksheetFunction.Average(drawdown)
    gDDMax = WorksheetFunction.Max(drawdown)

    ' Statistiques sur le prix final
    gPrixMoyen = WorksheetFunction.Average(prixFinal)
    gEcartTypePrix = WorksheetFunction.StDev_S(prixFinal)
    gPrixMedian = WorksheetFunction.Median(prixFinal)
    gPrixPire = WorksheetFunction.Min(prixFinal)
    gRendMoyen = WorksheetFunction.Average(rendFinal)

End Sub


' Moyenne des rendements inferieurs ou egaux a un seuil
Function MoyenneQueue(rend() As Double, seuil As Double) As Double
    Dim i As Long, nb As Long
    Dim somme As Double
    For i = LBound(rend) To UBound(rend)
        If rend(i) <= seuil Then
            somme = somme + rend(i)
            nb = nb + 1
        End If
    Next i
    If nb > 0 Then MoyenneQueue = somme / nb
End Function


' ============================================================
'  NOTE DE RESISTANCE AU KRACH (convention pedagogique)
'  score = 100 - 100 x CVaR95 - 50 x Proba(krach), borne entre 0 et 100
' ============================================================
Function ScoreRisque(cvar95 As Double, probaKrach As Double) As Double
    Dim s As Double
    s = 100 - 100 * cvar95 - 50 * probaKrach
    If s < 0 Then s = 0
    If s > 100 Then s = 100
    ScoreRisque = Round(s, 0)
End Function

Function NoteLettre(score As Double) As String
    Select Case score
        Case Is >= 75: NoteLettre = "A"
        Case Is >= 60: NoteLettre = "B"
        Case Is >= 45: NoteLettre = "C"
        Case Is >= 30: NoteLettre = "D"
        Case Else:     NoteLettre = "E"
    End Select
End Function

Function NoteLibelle(score As Double) As String
    Select Case score
        Case Is >= 75: NoteLibelle = "Tres resilient"
        Case Is >= 60: NoteLibelle = "Resilient"
        Case Is >= 45: NoteLibelle = "Risque modere"
        Case Is >= 30: NoteLibelle = "Risque eleve"
        Case Else:     NoteLibelle = "Risque de krach severe"
    End Select
End Function

Function NoteCouleur(score As Double) As Long
    Select Case score
        Case Is >= 60: NoteCouleur = COUL_VERT
        Case Is >= 30: NoteCouleur = COUL_ORANGE
        Case Else:     NoteCouleur = COUL_ROUGE
    End Select
End Function


' ============================================================
'  MACRO PRINCIPALE : bouton "Lancer la simulation"
' ============================================================
Sub Lancer_Simulation()

    Dim chemins() As Double, drawdown() As Double, rend1j() As Double
    Dim debut As Double, duree As Double

    If Not LireParametres() Then Exit Sub

    debut = Timer
    Application.ScreenUpdating = False

    Randomize                       ' nouvelle graine a chaque simulation

    Call SimulerMonteCarlo(pModele, pNbSim, pHorizon, chemins, drawdown, rend1j)
    Call CalculerIndicateurs(chemins, drawdown, rend1j, pNbSim, pHorizon)
    Call EcrireDonneesGraphiques(chemins, pNbSim, pHorizon)
    Call GraphiqueTrajectoires(pHorizon)
    Call GraphiqueHistogramme

    duree = Timer - debut
    Call AfficherResultats(duree)
 
    Application.ScreenUpdating = True
    ThisWorkbook.Sheets(F_SIMU).Activate

    MsgBox "Simulation terminée (" & pNbSim & " trajectoires, " & Format(duree, "0.0") & " s)." & vbNewLine & vbNewLine & _
           "VaR 95 % : " & Format(gVaR95, "0.0%") & vbNewLine & _
           "CVaR 95 % : " & Format(gCVaR95, "0.0%") & vbNewLine & _
           "Probabilité de krach (DD >= 20 %) : " & Format(gProbaKrach, "0.0%"), _
           vbInformation, "Monte Carlo"

End Sub


' ------------------------------------------------------------
' Ecriture des resultats sur la feuille Simulateur
' ------------------------------------------------------------
Sub AfficherResultats(duree As Double)

    Dim ws As Worksheet
    Dim score As Double, ratio As Double
    Dim icBas As Double, icHaut As Double
    Dim avecSauts As Boolean, nbKrachsAttendus As Double

    Set ws = ThisWorkbook.Sheets(F_SIMU)

 ' --- 4 Cartes principales alignées sur H6, K6, N6, Q6 ---
    ws.Range("H7").Value = gVaR95
    ws.Range("H8").Value = "Horizon " & pHorizon & " j (95 %)"

    ws.Range("K7").Value = gCVaR95
    ws.Range("K8").Value = "Perte moy. des 5 % pires"

    ws.Range("N7").Value = gProbaPerte
    ws.Range("N8").Value = "Rendement moyen : " & Format(gRendMoyen, "+0.0%;-0.0%")

    ws.Range("Q7").Value = gProbaKrach
    ws.Range("Q8").Value = "Drawdown max : " & Format(gDDMax, "0.0%")

    ws.Range("H7,K7,N7,Q7").Font.Color = COUL_TEXTE
    ws.Range("H7,K7,N7,Q7").Font.Size = 16
    ws.Range("H7,K7,N7,Q7").Font.Bold = True
    ws.Range("H7,K7,N7,Q7").NumberFormat = "0.0%"
    ws.Range("H8,K8,N8,Q8").Font.Color = COUL_GRIS
    ws.Range("H8,K8,N8,Q8").Font.Size = 8

    ' --- Petites cartes (lignes 11 et 14) ---
    ws.Range("M11").Value = gVaR99_1j
    ws.Range("O11").Value = gVaR99
    ws.Range("Q11").Value = gPrixMedian
    ws.Range("M14").Value = gPrixPire
    If gVaR95 > 0 Then
        ratio = gVaR99 / gVaR95
        ws.Range("O14").Value = ratio
    Else
        ws.Range("O14").Value = "n.d."
    End If
    ws.Range("Q14").Value = duree

    ' --- Intervalle de confiance a 95 % (ligne 20) ---
    icBas = gPrixMoyen - 1.96 * gEcartTypePrix / Sqr(pNbSim)
    icHaut = gPrixMoyen + 1.96 * gEcartTypePrix / Sqr(pNbSim)
    ws.Range("M20").Value = "[ " & Format(icBas, "#,##0") & " ; " & Format(icHaut, "#,##0") & " ] pts   (moyenne : " & _
                            Format(gPrixMoyen, "#,##0") & " pts, depart : " & Format(pS0, "#,##0") & ")"

   ' --- Note de resistance au krach ---
    score = ScoreRisque(gCVaR95, gProbaKrach)
    With ws.Range("M22")
        .Value = NoteLettre(score)
        .Font.Color = NoteCouleur(score)
        .Font.Size = 24
        .Font.Bold = True
    End With
    ws.Range("O22").Value = NoteLibelle(score)
    ws.Range("O22").Font.Color = NoteCouleur(score)
    ws.Range("O23").Value = "Score de resilience : " & score & " / 100"
    ws.Range("O23").Font.Color = NoteCouleur(score)
    ws.Range("O24").Value = String(Round(score / 5, 0), ChrW(9608)) & String(20 - Round(score / 5, 0), ChrW(9617))
    ws.Range("O24").Font.Color = NoteCouleur(score)

    ' --- Diagnostic automatique ---
    avecSauts = (InStr(pModele, "sauts") > 0)

    ws.Range("M27").Value = ChrW(8226) & " Sur " & Format(pNbSim, "#,##0") & " trajectoires, " & Format(gProbaKrach, "0.0%") & _
                            " subissent une baisse d'au moins 20 % depuis leur plus haut (marche baissier)."

    ws.Range("M28").Value = ChrW(8226) & " Dans les 5 % pires scenarios, la perte moyenne (CVaR) est de " & Format(gCVaR95, "0.0%") & _
                            ", contre une VaR 95 % de " & Format(gVaR95, "0.0%") & "."

    If ratio > 1.45 Then
        ws.Range("M29").Value = ChrW(8226) & " Ratio VaR99/VaR95 = " & Format(ratio, "0.00") & " > 1,41 (loi normale) : " & _
                                "la queue gauche est plus épaisse que celle d'une gaussienne."
    Else
        ws.Range("M29").Value = ChrW(8226) & " Ratio VaR99/VaR95 = " & Format(ratio, "0.00") & ", proche de 1,41 (loi normale)."
    End If

    Dim pireHist As Variant
    pireHist = ThisWorkbook.Sheets(F_CALIB).Range("H14").Value
    If IsNumeric(pireHist) Then
        ws.Range("M30").Value = ChrW(8226) & " VaR 99 % sur une seance : " & Format(gVaR99_1j, "0.00%") & _
                            "  (pire seance historique : " & Format(pireHist, "0.00%") & ")."
    Else
        ws.Range("M30").Value = ChrW(8226) & " VaR 99 % sur une seance : " & Format(gVaR99_1j, "0.00%") & _
                            "  (pire seance historique : n.d.)."
    End If

    If avecSauts Then
        nbKrachsAttendus = pLambda * pHorizon / JOURS_AN
        ws.Range("M31").Value = ChrW(8226) & " Sauts de Merton : en moyenne " & Format(nbKrachsAttendus, "0.0") & _
                                " krach(s) par trajectoire sur l'horizon, de " & Format(pSeverite, "0%") & " chacun."
    Else
        ws.Range("M31").Value = ChrW(8226) & " Aucun saut simulé : les baisses viennent uniquement de la diffusion (" & pModele & ")."
    End If

    ws.Range("M32").Value = ChrW(8226) & " Conclusion : note " & NoteLettre(score) & " (" & LCase(NoteLibelle(score)) & ")."
    ws.Range("M27:M32").Font.Color = COUL_TEXTE
    ws.Range("M11").NumberFormat = "0.0%"
    ws.Range("O11").NumberFormat = "0.0%"
    ws.Range("Q11").NumberFormat = "#,##0"
    ws.Range("M14").NumberFormat = "#,##0"
    ws.Range("O14").NumberFormat = "0.00"
    ws.Range("Q14").NumberFormat = "0.0"" s"""
End Sub

' ------------------------------------------------------------
' Bouton "Reinitialiser" : remet les valeurs par defaut
' ------------------------------------------------------------
Sub Reinitialiser()

    Dim ws As Worksheet, wsCal As Worksheet
    Dim cellule As Variant

    Set ws = ThisWorkbook.Sheets(F_SIMU)
    Set wsCal = ThisWorkbook.Sheets(F_CALIB)

    ' Valeurs par defaut des curseurs (cellules liees)
    ws.Range("AA28").Value = 5
    ws.Range("AA31").Value = 7
    ws.Range("AA34").Value = 252
    ws.Range("AA37").Value = 1000
    ws.Range("E8").Formula = "=AA28/10"
    ws.Range("E11").Formula = "=-AA31/100"
    ws.Range("E14").Formula = "=AA34"
    ws.Range("E17").Formula = "=AA37"
    ws.Calculate
    ws.Range("E20").Value = "Student-t + sauts"
    ws.Range("E24").Value = 0.03

    If IsNumeric(wsCal.Range("F10").Value) And wsCal.Range("F10").Value <> "" Then
        ws.Range("E21").Value = wsCal.Range("F10").Value
        ws.Range("E22").Value = wsCal.Range("B10").Value
        If IsNumeric(wsCal.Range("E14").Value) Then
            ws.Range("E23").Value = wsCal.Range("E14").Value
        End If
    End If

    ' Effacer les resultats
    For Each cellule In Array("H7", "K7", "N7", "Q7", "M11", "O11", "Q11", "M14", "O14", "Q14", "M20", "M22")
    ws.Range(cellule).Value = ChrW(8212)
    Next cellule
    For Each cellule In Array("H8", "K8", "N8", "Q8", "M27", "M28", "M29", "M30", "M31", "M32", "O22")
    ws.Range(cellule).Value = ""
    Next cellule
    ws.Range("O23").Value = "Lancez une simulation"
    ws.Range("O24").Value = "Score de résilience : " & ChrW(8212) & " / 100"
    
    On Error Resume Next
    ws.ChartObjects("GraphTrajectoires").Delete
    ws.ChartObjects("GraphHistogramme").Delete
    On Error GoTo 0

End Sub

