Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub AbilitaModifiche_Click()
On Error GoTo Err_AbilitaModifiche_Click
    If AtletaOrig <> AtletaDest Then
        Dim SqlAggIscritti As String
        Dim sqlAggIscrizioni As String
        Dim SqlAggAtleti As String
        Dim SqlAggStaffette As String
        Dim SqlAggSocietaDest As String
        Dim SqlIscrizioniAnomale As String
        Dim rs As Object
        Set rs = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)

        SqlAggIscritti = "UPDATE MeetingIscritti SET MeetingIscritti.CodiceAtleta = """ & [Forms]![UnioneCodiciAtleti]![AtletaDest] & """"
        SqlAggIscritti = SqlAggIscritti & " WHERE MeetingIscritti.CodiceAtleta = """ & [Forms]![UnioneCodiciAtleti]![AtletaOrig] & """;"
        SqlAggSocietaDest = "UPDATE MeetingAtleti SET MeetingAtleti.CodSocietà = """ & Forms!UnioneCodiciAtleti!SocietàOrig & """"
        SqlAggSocietaDest = SqlAggSocietaDest & " WHERE MeetingAtleti.CodiceAtleta=""" & Forms!UnioneCodiciAtleti!AtletaDest & """ AND MeetingAtleti.CodSocietà=""" & Forms!Parametri!Fittizio & """"

        SqlAggStaffette = "UPDATE Staffette SET Staffette.CodiceAtleta1 = IIf([CodiceAtleta1]= """ & AtletaOrig & """,""" & AtletaDest & """,[Staffette]![CodiceAtleta1]), Staffette.CodiceAtleta2 = IIf([CodiceAtleta2]= """ & AtletaOrig & """,""" & AtletaDest & """,[Staffette]![CodiceAtleta2]), Staffette.CodiceAtleta3 = IIf([CodiceAtleta3]= """ & AtletaOrig & """,""" & AtletaDest & """,[Staffette]![CodiceAtleta3]), Staffette.CodiceAtleta4 = IIf([CodiceAtleta4]= """ & AtletaOrig & """,""" & AtletaDest & """,[Staffette]![CodiceAtleta4]);"

        DoCmd.SetWarnings False
        On Error Resume Next
        'unifico le iscrizioni sotto un unico codice atleta (stessa localita con gare assegnate ad entrambi i codici)
        SqlIscrizioniAnomale = "UPDATE MeetingIscrizioni INNER JOIN MeetingIscrizioni AS MeetingIscrizioni_1 " & _
            "ON MeetingIscrizioni.IdLocalità = MeetingIscrizioni_1.IdLocalità SET MeetingIscrizioni.CodiceAtleta = " & _
            "[MeetingIscrizioni_1]![CodiceAtleta] WHERE MeetingIscrizioni.CodiceAtleta =""" & Me.CodiceAtletaOrig & _
            """ And MeetingIscrizioni_1.CodiceAtleta =""" & Me.CodiceAtletaDest & """"
        CurrentDb.Execute SqlIscrizioniAnomale

        On Error GoTo Err_AbilitaModifiche_Click
        CurrentDb.Execute "delete * from IscrizioniNulle"
        DoCmd.OpenQuery ("QCmdAccodaIscrizioniNulle")
        DoCmd.OpenQuery ("QCmdCancIscrizioniNulle")
        On Error Resume Next
        CurrentProject.Connection.Execute SqlAggIscritti
        On Error GoTo Err_AbilitaModifiche_Click
        CurrentProject.Connection.Execute SqlAggStaffette
        CurrentDb.Execute "DELETE * FROM MeetingIscritti WHERE MeetingIscritti.CodiceAtleta = '" & AtletaOrig & "'"
        CurrentDb.Execute SqlAggSocietaDest
        CurrentDb.Execute "DELETE * FROM MeetingAtleti WHERE MeetingAtleti.CodiceAtleta = '" & AtletaOrig & "'"
        CurrentDb.Execute "UPDATE MeetingAtleti SET MeetingAtleti.CodiceIncongruente = Null WHERE MeetingAtleti.CodiceAtleta=""" & Me.CodiceAtletaDest & """"
        AtletaOrig.Requery
        Me.SocietàDest.Requery
        DoCmd.SetWarnings True

    End If
Exit_AbilitaModifiche_Click:
        Exit Sub
Err_AbilitaModifiche_Click:
        DoCmd.SetWarnings True
        MsgBox Err.Description
        Resume Exit_AbilitaModifiche_Click
End Sub

Private Sub AtletaDest_AfterUpdate()
    CodiceAtletaDest = AtletaDest
    SessoDest = DLookup("Sesso", "MeetingAtleti", "CodiceAtleta = '" & AtletaDest & "'")
    DataNascitaDest = DLookup("DataNascita", "MeetingAtleti", "CodiceAtleta = '" & AtletaDest & "'")
    AnnoNascitaDest = DLookup("AnnoNascita", "MeetingAtleti", "CodiceAtleta = '" & AtletaDest & "'")
    TipoAtletaDest = DLookup("TipoAtleta", "MeetingAtleti", "CodiceAtleta = '" & AtletaOrig & "'")
    CategoriaDest = DLookup("Categoria", "Categorie", "AnnoNascita = " & AnnoNascitaDest & " and TipoAtleta = '" & TipoAtletaDest & "'")
    SocietàDest = DLookup("CodSocietà", "MeetingAtleti", "CodiceAtleta = '" & AtletaDest & "'")
End Sub

Private Sub AtletaOrig_AfterUpdate()
    CodiceAtletaOrig = AtletaOrig
    SessoOrig = DLookup("Sesso", "MeetingAtleti", "CodiceAtleta = '" & AtletaOrig & "'")
    DataNascitaOrig = DLookup("DataNascita", "MeetingAtleti", "CodiceAtleta = '" & AtletaOrig & "'")
    AnnoNascitaOrig = DLookup("AnnoNascita", "MeetingAtleti", "CodiceAtleta = '" & AtletaOrig & "'")
    TipoAtletaOrig = DLookup("TipoAtleta", "MeetingAtleti", "CodiceAtleta = '" & AtletaOrig & "'")
    CategoriaOrig = DLookup("Categoria", "Categorie", "AnnoNascita = " & AnnoNascitaOrig & " and TipoAtleta = '" & TipoAtletaOrig & "'")
    SocietàOrig = DLookup("CodSocietà", "MeetingAtleti", "CodiceAtleta = '" & AtletaOrig & "'")
End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click
End Sub

Private Sub Form_Activate()
    Me.AtletaOrig.SetFocus
End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
