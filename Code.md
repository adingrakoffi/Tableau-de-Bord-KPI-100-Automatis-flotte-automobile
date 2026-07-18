Sub AutomatiserEtOptimiserFlotte()
    Dim wsData As Worksheet
    Dim wsDash As Worksheet
    Dim i As Long, lastRow As Long
    Dim rDash As Long
    
    Dim ConsoReelle As Double, BudgetConso As Double, Ecart As Double
    Dim ScoreSecu As Long, ClesDA As String, StatutOp As String
    Dim DateRev As Variant, Marque As String, FreqGarage As Long
    Dim CostFuel As Double, CostRep As Double, TCO As Double
    
    ' Compteurs Globaux
    Dim TotalVehicules As Long
    Dim TotalAnomalies As Long
    Dim TotalSecu As Long
    Dim TotalEflow As Long
    Dim TotalOptim As Long
    Dim TotalRas As Long
    
    Set wsData = ThisWorkbook.Sheets("Données Flotte")
    Set wsDash = ThisWorkbook.Sheets("Tableau de Bord")
    
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row
    TotalVehicules = lastRow - 3
    
    ' Réinitialisation des compteurs
    TotalAnomalies = 0: TotalSecu = 0: TotalEflow = 0: TotalOptim = 0: TotalRas = 0
    
    Application.ScreenUpdating = False
    
    ' --- ÉTAPE 1 : NETTOYAGE PRÉALABLE DU TABLEAU DE BORD (Sauf En-tête KPI) ---
    On Error Resume Next
    wsDash.ChartObjects.Delete
    wsDash.Rows("8:200").Clear
    On Error GoTo 0
    
    ' --- ÉTAPE 2 : LOGIQUE DE TRI ET TRAITEMENT DES 5 PILIERS ---
    For i = 4 To lastRow
        ConsoReelle = wsData.Cells(i, 9).Value
        BudgetConso = wsData.Cells(i, 10).Value
        Ecart = wsData.Cells(i, 11).Value
        ScoreSecu = wsData.Cells(i, 20).Value
        ClesDA = wsData.Cells(i, 18).Value
        
        ' Incrémentation des compteurs et marquage
        If Ecart > 30 Then
            wsData.Cells(i, 21).Value = "?? ANOMALIE CONSO"
            wsData.Cells(i, 21).Interior.Color = RGB(255, 235, 156)
            wsData.Cells(i, 21).Font.Color = RGB(156, 101, 0)
            TotalAnomalies = TotalAnomalies + 1
        ElseIf ScoreSecu < 75 Then
            wsData.Cells(i, 21).Value = "?? ALERTE SÉCURITÉ"
            wsData.Cells(i, 21).Interior.Color = RGB(255, 199, 206)
            wsData.Cells(i, 21).Font.Color = RGB(156, 0, 6)
            TotalSecu = TotalSecu + 1
        ElseIf ClesDA = "En attente DA" Or ClesDA = "En attente BC" Then
            wsData.Cells(i, 21).Value = "? EFLOW EN COURS"
            wsData.Cells(i, 21).Interior.Color = RGB(217, 225, 242)
            TotalEflow = TotalEflow + 1
        ElseIf Ecart <= 0 And ScoreSecu > 90 Then
            wsData.Cells(i, 21).Value = "?? OPTIMISATION"
            wsData.Cells(i, 21).Interior.Color = RGB(198, 239, 206)
            TotalOptim = TotalOptim + 1
        Else
            wsData.Cells(i, 21).Value = "?? RAS"
            wsData.Cells(i, 21).Interior.Color = xlNone
            TotalRas = TotalRas + 1
        End If
    Next i
    
    ' Mise à jour immédiate des 4 cartes KPI principales du haut
    wsDash.Cells(5, 1).Value = TotalVehicules
    wsDash.Cells(5, 3).Formula = "=SUM('Données Flotte'!M4:M" & lastRow & ")+SUM('Données Flotte'!P4:P" & lastRow & ")"
    wsDash.Cells(5, 5).Formula = "=SUM('Données Flotte'!I4:I" & lastRow & ")"
    wsDash.Cells(5, 7).Value = TotalAnomalies + TotalSecu
    
    ' --- ÉTAPE 3 : ARCHITECTURE DU TABLEAU DE SYNTHÈSE OPÉRATIONNEL ---
    wsDash.Cells(8, 1).Value = "ANALYSE DE DISPONIBILITÉ ET SUIVI TECHNIQUE PAR VÉHICULE"
    wsDash.Cells(8, 1).Font.Bold = True
    wsDash.Cells(8, 1).Font.Size = 12
    wsDash.Cells(8, 1).Font.Color = RGB(31, 78, 120)
    
    ' En-têtes du rapport détaillé
    Dim headers As Variant
    headers = Array("ID Véhicule", "Marque/Modèle", "Statut Opér.", "Alerte Révision (J-7)", "Conso (L)", "Coût Carb. (€)", "Coût Panne (€)", "Fréq. Garage")
    For i = 0 To UBound(headers)
        wsDash.Cells(10, i + 1).Value = headers(i)
        wsDash.Cells(10, i + 1).Font.Bold = True
        wsDash.Cells(10, i + 1).Interior.Color = RGB(31, 78, 120)
        wsDash.Cells(10, i + 1).Font.Color = RGB(255, 255, 255)
    Next i
    
    rDash = 11
    For i = 4 To lastRow
        Marque = wsData.Cells(i, 3).Value
        StatutOp = wsData.Cells(i, 5).Value
        DateRev = wsData.Cells(i, 8).Value
        ConsoReelle = wsData.Cells(i, 9).Value
        CostFuel = wsData.Cells(i, 13).Value
        CostRep = wsData.Cells(i, 16).Value
        FreqGarage = wsData.Cells(i, 15).Value
        
        wsDash.Cells(rDash, 1).Value = wsData.Cells(i, 1).Value
        wsDash.Cells(rDash, 2).Value = Marque
        wsDash.Cells(rDash, 3).Value = StatutOp
        
        ' Gestion de la disponibilité
        If StatutOp <> "Opérationnel" Then
            wsDash.Cells(rDash, 3).Interior.Color = RGB(255, 199, 206) ' Rouge
        Else
            wsDash.Cells(rDash, 3).Interior.Color = RGB(198, 239, 206) ' Vert
        End If
        
        ' Alerte révision prédictive J-7
        If IsDate(DateRev) Then
            If CDate(DateRev) - Date <= 7 And CDate(DateRev) >= Date Then
                wsDash.Cells(rDash, 4).Value = "?? RÉVISION PROCHE"
                wsDash.Cells(rDash, 4).Interior.Color = RGB(255, 199, 206)
            Else
                wsDash.Cells(rDash, 4).Value = "Ok"
            End If
        Else
            wsDash.Cells(rDash, 4).Value = "Non Planifiée"
        End If
        
        wsDash.Cells(rDash, 5).Value = ConsoReelle
        wsDash.Cells(rDash, 6).Value = CostFuel
        wsDash.Cells(rDash, 7).Value = CostRep
        wsDash.Cells(rDash, 8).Value = FreqGarage
        
        ' Formatages monétaires et numériques
        wsDash.Cells(rDash, 5).NumberFormat = "#,##0 L"
        wsDash.Cells(rDash, 6).NumberFormat = "#,##0.00 €"
        wsDash.Cells(rDash, 7).NumberFormat = "#,##0.00 €"
        
        rDash = rDash + 1
    Next i
    
    ' --- ÉTAPE 4 : RESTRUCTURATION DE LA MATRICE DU GRAPHIQUE HISTOGRAMME ---
    ' Table d'alimentation propre positionnée en colonnes K et L
    wsDash.Cells(10, 11).Value = "Catégorie"
    wsDash.Cells(10, 12).Value = "Volume"
    wsDash.Cells(11, 11).Value = "Anomalies Conso"
    wsDash.Cells(11, 12).Value = TotalAnomalies
    wsDash.Cells(12, 11).Value = "Alerte Sécurité"
    wsDash.Cells(12, 12).Value = TotalSecu
    wsDash.Cells(13, 11).Value = "Eflow en cours"
    wsDash.Cells(13, 12).Value = TotalEflow
    wsDash.Cells(14, 11).Value = "Optimisés / RAS"
    wsDash.Cells(14, 12).Value = TotalOptim + TotalRas
    
    ' Construction du graphique épuré
    Dim monGraphe As ChartObject
    Set monGraphe = wsDash.ChartObjects.Add(Left:=wsDash.Cells(10, 14).Left, _
                                          Top:=wsDash.Cells(10, 14).Top, _
                                          Width:=460, Height:=260)
    With monGraphe.Chart
        .SetSourceData Source:=wsDash.Range("K10:L14")
        .ChartType = xlColumnClustered
        .HasTitle = True
        .ChartTitle.Text = "Répartition Globale des Alertes Flotte"
        .Legend.Delete
    End With
    
    wsDash.Columns("A:H").AutoFit
    Application.ScreenUpdating = True
    MsgBox "Analyse terminée ! Le tableau de bord a été nettoyé, consolidé et mis à jour.", vbInformation, "Succès"
End Sub

Sub NettoyerTableauDeBord()
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Sheets("Tableau de Bord")
    
    Application.ScreenUpdating = False
    On Error Resume Next
    wsDash.ChartObjects.Delete
    wsDash.Rows("8:500").Clear
    wsDash.Range("A5,C5,E5,G5").Value = ""
    On Error GoTo 0
    Application.ScreenUpdating = True
    MsgBox "Tableau de bord entièrement réinitialisé !", vbExclamation, "Nettoyage"
End Sub

Sub ImprimerTableauDeBord()
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Sheets("Tableau de Bord")
    
    With wsDash.PageSetup
        .Orientation = xlLandscape ' Mode Paysage pour tout faire tenir
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintGridlines = True
    End With
    
    wsDash.PrintOut Preview:=True
End Sub

