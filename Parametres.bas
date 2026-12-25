Attribute VB_Name = "Parametres"
Option Explicit

' ============================================================
' Module : Parametres
' Objectif : regrouper toutes les constantes du projet
'            (noms des feuilles, couleurs, constantes financieres)
'            -> bonne pratique du cours : pas de valeurs "en dur"
' ============================================================

' --- Noms des feuilles ---
Public Const F_ACCUEIL As String = "Accueil"
Public Const F_SIMU As String = "Simulateur"
Public Const F_CALIB As String = "Calibration"
Public Const F_DONNEES As String = "Donnees_SP500"
Public Const F_CALCULS As String = "Calculs"

' --- Constantes financieres ---
Public Const JOURS_AN As Long = 252          ' nombre de seances de bourse par an
Public Const SEUIL_KRACH As Double = 0.2     ' drawdown de 20 % = marche baissier (krach)
Public Const PI As Double = 3.14159265358979

' --- Constantes d'affichage ---
Public Const NB_TRAJ_GRAPHE As Long = 20     ' trajectoires dessinees sur le graphique
Public Const NB_CLASSES As Long = 30         ' nombre de barres de l'histogramme
Public Const GRAINE As Long = 2026           ' graine fixe pour la comparaison des modeles

' --- Couleurs du theme sombre (valeur de RGB(r, g, b)) ---
Public Const COUL_FOND As Long = 2101771      ' RGB(11, 18, 32)
Public Const COUL_CARTE As Long = 3877150     ' RGB(30, 41, 59)
Public Const COUL_BORD As Long = 5587251      ' RGB(51, 65, 85)
Public Const COUL_TEXTE As Long = 15788258    ' RGB(226, 232, 240)
Public Const COUL_GRIS As Long = 12100500     ' RGB(148, 163, 184)
Public Const COUL_BLEU As Long = 16155195     ' RGB(59, 130, 246)
Public Const COUL_ROUGE As Long = 4474095     ' RGB(239, 68, 68)
Public Const COUL_VERT As Long = 6210850      ' RGB(34, 197, 94)
Public Const COUL_ORANGE As Long = 761589     ' RGB(245, 158, 11)
Public Const COUL_VIOLET As Long = 16419751   ' RGB(167, 139, 250)
Public Const COUL_ENTETE As Long = 2562065    ' RGB(17, 24, 39)
