Attribute VB_Name = "ModComparateur"
'===============================================================================
' Simulateur de cout de la vie a l'etranger
'
' Compare le cout de la vie mensuel (logement, nourriture, transport) entre
' deux pays et calcule le salaire annuel necessaire dans le pays de destination
' pour garder le meme niveau de vie.
'
' Point d'entree : LancerComparateur (Alt + F8)
' Donnees        : feuille "DonneesPays", une ligne par pays (montants en euros)
' Resultat       : feuille "Comparaison" (tableau, salaire equivalent, 3 graphiques)
'===============================================================================
Option Explicit

Private Const FEUILLE_DONNEES As String = "DonneesPays"
Private Const FEUILLE_RESULTAT As String = "Comparaison"

' Colonnes de la feuille DonneesPays
Private Const COL_PAYS As Long = 1
Private Const COL_LOGEMENT As Long = 2
Private Const COL_NOURRITURE As Long = 3
Private Const COL_TRANSPORT As Long = 4
Private Const COL_REVENU_REF As Long = 7
Private Const COL_SEUIL_PAUVRETE As Long = 8
Private Const COL_SALAIRE_BAS As Long = 9
Private Const COL_SALAIRE_HAUT As Long = 10

Private Type Pays
    Nom As String
    Logement As Double
    Nourriture As Double
    Transport As Double
    RevenuReference As Double
    SeuilPauvrete As Double
    SalaireBas As Double
    SalaireHaut As Double
End Type


'-------------------------------------------------------------------------------
' Point d'entree : saisie utilisateur puis comparaison
'-------------------------------------------------------------------------------
Public Sub LancerComparateur()
    Dim pays1 As String, pays2 As String, saisie As String

    pays1 = Trim$(InputBox("Votre pays actuel :", "Comparateur de cout de la vie"))
    If pays1 = "" Then Exit Sub

    pays2 = Trim$(InputBox("Pays de destination :", "Comparateur de cout de la vie"))
    If pays2 = "" Then Exit Sub

    saisie = InputBox("Votre salaire annuel actuel (EUR) :", "Comparateur de cout de la vie")
    If saisie = "" Then Exit Sub
    If Not IsNumeric(saisie) Then
        MsgBox "Le salaire doit etre un nombre.", vbExclamation
        Exit Sub
    End If
    If CDbl(saisie) <= 0 Then
        MsgBox "Le salaire doit etre positif.", vbExclamation
        Exit Sub
    End If

    ComparerCoutDeVie pays1, pays2, CDbl(saisie)
End Sub


'-------------------------------------------------------------------------------
' Coeur du calcul (peut aussi etre appele depuis un formulaire)
'-------------------------------------------------------------------------------
Public Sub ComparerCoutDeVie(ByVal nomPays1 As String, ByVal nomPays2 As String, ByVal salaireActuel As Double)
    Dim p1 As Pays, p2 As Pays
    Dim cout1 As Double, cout2 As Double, salaireEquivalent As Double
    Dim ws As Worksheet

    If Not ChargerPays(nomPays1, p1) Then
        MsgBox "Pays introuvable dans la feuille " & FEUILLE_DONNEES & " : " & nomPays1, vbExclamation
        Exit Sub
    End If
    If Not ChargerPays(nomPays2, p2) Then
        MsgBox "Pays introuvable dans la feuille " & FEUILLE_DONNEES & " : " & nomPays2, vbExclamation
        Exit Sub
    End If

    cout1 = CoutMensuel(p1)
    cout2 = CoutMensuel(p2)
    If cout1 <= 0 Then
        MsgBox "Cout de la vie invalide pour " & p1.Nom & ".", vbCritical
        Exit Sub
    End If

    ' Salaire equivalent : le salaire actuel ajuste du rapport des couts de la vie
    salaireEquivalent = salaireActuel * cout2 / cout1

    Application.ScreenUpdating = False
    Set ws = PreparerFeuilleResultat()
    EcrireTableau ws, p1, p2, salaireActuel, salaireEquivalent
    AjouterGraphiqueCouts ws
    AjouterGraphiqueRepartition ws, p1, salaireActuel, "Vous", 20
    AjouterGraphiqueRepartition ws, p2, salaireEquivalent, "Vous (salaire equivalent)", 440
    Application.ScreenUpdating = True

    ws.Activate
    ws.Range("A1").Select
    MsgBox "Salaire equivalent en " & p2.Nom & " : " & Format(salaireEquivalent, "#,##0") & " EUR par an.", vbInformation
End Sub


'-------------------------------------------------------------------------------
' Lecture des donnees
'-------------------------------------------------------------------------------
Private Function ChargerPays(ByVal nom As String, ByRef p As Pays) As Boolean
    Dim ws As Worksheet
    Dim i As Long, derniereLigne As Long

    Set ws = ThisWorkbook.Worksheets(FEUILLE_DONNEES)
    derniereLigne = ws.Cells(ws.Rows.Count, COL_PAYS).End(xlUp).Row

    For i = 2 To derniereLigne
        If LCase$(Trim$(ws.Cells(i, COL_PAYS).Value)) = LCase$(nom) Then
            p.Nom = ws.Cells(i, COL_PAYS).Value
            p.Logement = EnNombre(ws.Cells(i, COL_LOGEMENT).Value)
            p.Nourriture = EnNombre(ws.Cells(i, COL_NOURRITURE).Value)
            p.Transport = EnNombre(ws.Cells(i, COL_TRANSPORT).Value)
            p.RevenuReference = EnNombre(ws.Cells(i, COL_REVENU_REF).Value)
            p.SeuilPauvrete = EnNombre(ws.Cells(i, COL_SEUIL_PAUVRETE).Value)
            p.SalaireBas = EnNombre(ws.Cells(i, COL_SALAIRE_BAS).Value)
            p.SalaireHaut = EnNombre(ws.Cells(i, COL_SALAIRE_HAUT).Value)
            ChargerPays = True
            Exit Function
        End If
    Next i

    ChargerPays = False
End Function

' Convertit une cellule en nombre, y compris un texte avec espaces ("39 000")
Private Function EnNombre(ByVal v As Variant) As Double
    Dim s As String
    If IsNumeric(v) Then
        EnNombre = CDbl(v)
        Exit Function
    End If
    s = CStr(v)
    s = Replace(s, ChrW(8239), "")   ' espace fine insecable
    s = Replace(s, ChrW(160), "")    ' espace insecable
    s = Replace(s, " ", "")
    If IsNumeric(s) Then EnNombre = CDbl(s) Else EnNombre = 0
End Function

Private Function CoutMensuel(ByRef p As Pays) As Double
    CoutMensuel = p.Logement + p.Nourriture + p.Transport
End Function


'-------------------------------------------------------------------------------
' Feuille de resultat
'-------------------------------------------------------------------------------
Private Function PreparerFeuilleResultat() As Worksheet
    Dim ws As Worksheet

    On Error Resume Next             ' la feuille n'existe peut-etre pas encore
    Set ws = ThisWorkbook.Worksheets(FEUILLE_RESULTAT)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = FEUILLE_RESULTAT
    Else
        ws.Cells.Clear
        Do While ws.ChartObjects.Count > 0   ' evite d'empiler les graphiques
            ws.ChartObjects(1).Delete
        Loop
    End If

    Set PreparerFeuilleResultat = ws
End Function

Private Sub EcrireTableau(ByVal ws As Worksheet, ByRef p1 As Pays, ByRef p2 As Pays, _
                          ByVal salaireActuel As Double, ByVal salaireEquivalent As Double)
    With ws
        .Range("A1:E1").Value = Array("Categorie (EUR / mois)", p1.Nom, p2.Nom, "Ecart (EUR)", "Ecart (%)")

        EcrireLigne ws, 2, "Logement", p1.Logement, p2.Logement
        EcrireLigne ws, 3, "Nourriture", p1.Nourriture, p2.Nourriture
        EcrireLigne ws, 4, "Transport", p1.Transport, p2.Transport
        EcrireLigne ws, 5, "Total mensuel", CoutMensuel(p1), CoutMensuel(p2)

        ' Mise en forme
        .Range("A1:E1").Font.Bold = True
        .Range("A1:E1").Interior.Color = RGB(31, 78, 120)
        .Range("A1:E1").Font.Color = RGB(255, 255, 255)
        .Range("A5:E5").Font.Bold = True
        .Range("A1:E5").Borders.Weight = xlThin
        .Range("B2:D5").NumberFormat = "#,##0"
        .Range("E2:E5").NumberFormat = "0.0%"

        ' Salaire equivalent
        .Range("A7").Value = "Salaire annuel actuel en " & p1.Nom
        .Range("B7").Value = salaireActuel
        .Range("A8").Value = "Salaire annuel equivalent en " & p2.Nom
        .Range("B8").Value = salaireEquivalent
        .Range("B7:B8").NumberFormat = "#,##0 ""EUR"""
        .Range("A8:B8").Font.Bold = True
        .Range("A8:B8").Font.Color = RGB(192, 0, 0)

        .Columns("A:E").AutoFit
    End With
End Sub

Private Sub EcrireLigne(ByVal ws As Worksheet, ByVal ligne As Long, ByVal libelle As String, _
                        ByVal montant1 As Double, ByVal montant2 As Double)
    ws.Cells(ligne, 1).Value = libelle
    ws.Cells(ligne, 2).Value = montant1
    ws.Cells(ligne, 3).Value = montant2
    ws.Cells(ligne, 4).Value = montant2 - montant1
    If montant1 <> 0 Then ws.Cells(ligne, 5).Value = (montant2 - montant1) / montant1
End Sub


'-------------------------------------------------------------------------------
' Graphiques
'-------------------------------------------------------------------------------
' Histogramme des couts par categorie (lignes 2 a 4 du tableau)
Private Sub AjouterGraphiqueCouts(ByVal ws As Worksheet)
    Dim co As ChartObject
    Set co = ws.ChartObjects.Add(Left:=ws.Range("G1").Left, Top:=ws.Range("G1").Top, Width:=420, Height:=250)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=ws.Range("A1:C4")
        .HasTitle = True
        .ChartTitle.Text = "Cout de la vie mensuel par categorie (EUR)"
    End With
End Sub

' Position de l'utilisateur dans une repartition des revenus du pays.
' La courbe est une repartition cumulee illustrative entre le salaire bas et
' le salaire haut du pays (courbe convexe : peu de hauts revenus).
Private Sub AjouterGraphiqueRepartition(ByVal ws As Worksheet, ByRef p As Pays, _
                                        ByVal salaire As Double, ByVal libelle As String, _
                                        ByVal positionGauche As Double)
    Dim x(0 To 10) As Double, y(0 To 10) As Double
    Dim j As Long
    Dim co As ChartObject

    For j = 0 To 10
        y(j) = j * 10                                            ' % de la population
        x(j) = p.SalaireBas + (p.SalaireHaut - p.SalaireBas) * (j / 10) ^ 1.5
    Next j

    Set co = ws.ChartObjects.Add(Left:=positionGauche, Top:=ws.Range("A12").Top, Width:=400, Height:=280)
    With co.Chart
        .ChartType = xlXYScatterLines
        .HasTitle = True
        .ChartTitle.Text = "Repartition des revenus - " & p.Nom

        With .SeriesCollection.NewSeries
            .Name = "Repartition (illustrative)"
            .XValues = x
            .Values = y
        End With

        With .SeriesCollection.NewSeries
            .Name = "Seuil de pauvrete"
            .ChartType = xlXYScatterLinesNoMarkers
            .XValues = Array(p.SeuilPauvrete, p.SeuilPauvrete)
            .Values = Array(0, 100)
        End With

        With .SeriesCollection.NewSeries
            .Name = "Revenu de reference"
            .ChartType = xlXYScatterLinesNoMarkers
            .XValues = Array(p.RevenuReference, p.RevenuReference)
            .Values = Array(0, 100)
        End With

        With .SeriesCollection.NewSeries
            .Name = libelle
            .ChartType = xlXYScatter
            .XValues = Array(salaire)
            .Values = Array(50)
            .MarkerStyle = xlMarkerStyleCircle
            .MarkerSize = 9
            .MarkerForegroundColor = RGB(192, 0, 0)
            .MarkerBackgroundColor = RGB(192, 0, 0)
        End With
    End With
End Sub
