Attribute VB_Name = "Utility"
Option Compare Database
Option Explicit
Function eliminaCampo(ByVal dbs As Object, tabella As String, campo As String)

    Dim tdef As Object
    Set tdef = dbs.TableDefs(tabella)
    On Error Resume Next
    tdef.Fields.Delete campo
    If Err Then
        eliminaCampo = False
    Else
        eliminaCampo = True
    End If
End Function
Function aggiungiCampo(ByVal dbs As Object, tabella As String, campo As String, Tipo As Integer, _
    Optional dimensioni As Long, Optional incrementa As Boolean = False, _
    Optional default As Variant, Optional descr As String = "@") As Boolean

    Dim tdef As Object, fld As Object, fld2 As Object
    Dim prp As Object
    Set tdef = dbs.TableDefs(tabella)
    Set fld = tdef.CreateField(campo, Tipo, dimensioni)
    If fld.Type = dbLong And incrementa = True Then fld.Attributes = dbAutoIncrField
    If Not IsNull(dimensioni) Then fld.Size = dimensioni
    If Not IsMissing(default) Then fld.DefaultValue = default
    On Error Resume Next
    tdef.Fields.Append fld
    If descr <> "@" Then
        Set prp = fld.CreateProperty("description", dbText)
        prp.Value = descr
        fld.Properties.Append prp
    End If
    If Err Then
        aggiungiCampo = False
    Else
        aggiungiCampo = True
    End If
End Function
Function ModificaCampo_valoreiniziale(ByVal dbs As Object, tabella As String, campo As String, default As Variant) As Boolean

    Dim tdef As Object, fld As Object
    Set tdef = dbs.TableDefs(tabella)
    Set fld = tdef.Fields(campo)
    If Not IsMissing(default) Then fld.DefaultValue = default
    Set fld = Nothing
    Set tdef = Nothing
    If Err Then
        ModificaCampo_valoreiniziale = False
    Else
        ModificaCampo_valoreiniziale = True
    End If
End Function
Function modificaCampo(ByVal dbs As Object, tabella As String, campo As String, Tipo As String, _
    Optional dimensioni As Long) As Boolean

    Dim sqlTxt As String
    sqlTxt = "ALTER TABLE " & tabella & " ALTER COLUMN " & campo & " " & Tipo
    If dimensioni > 0 Then
        sqlTxt = sqlTxt & "(" & dimensioni & ")"
    End If
    dbs.Execute sqlTxt
    If Err Then
        modificaCampo = False
    Else
        modificaCampo = True
    End If
End Function
Function creaTabella_old(ByVal dbs As Object, tabella As String) As Boolean
    Dim tdf As Object, fld, fldindice As Object
    Dim idx As Object

    Set tdf = dbs.CreateTableDef(tabella)
    Set fld = tdf.CreateField("ID" & tabella, dbLong)
    fld.Attributes = fld.Attributes + dbAutoIncrField
On Error Resume Next
    ' Accoda i campi.
    tdf.Fields.Append fld
    ' Crea indice chiave primaria.
    Set idx = tdf.CreateIndex("ChiavePrimaria")
    Set fldindice = idx.CreateField("ID" & tabella, dbLong)
    ' Accoda i campi indice.
    idx.Fields.Append fldindice
    ' Imposta la proprietï¿½ Primary.
    idx.Primary = True
    ' Accoda indice.
    tdf.Indexes.Append idx
    ' Accoda oggetto TableDef.
    dbs.TableDefs.Append tdf
    dbs.TableDefs.Refresh
    If Err Then
        creaTabella_old = False
    Else
        creaTabella_old = True
    End If
End Function
Function creaTabella(ByVal dbs As Object, tabella As String, Optional NomeId As String, Optional incremento As Boolean = False) As Boolean
    Dim tdf As Object, fld, fldindice As Object
    Dim idx As Object

    Set tdf = dbs.CreateTableDef(tabella)
On Error Resume Next
    ' Accoda i campi.
    If Not IsNull(NomeId) And NomeId <> "" Then
        Set fld = tdf.CreateField(NomeId, dbLong)
        If incremento Then
            fld.Attributes = fld.Attributes + dbAutoIncrField
        End If
    Else
        Set fld = tdf.CreateField("ID" & tabella, dbLong)
        fld.Attributes = fld.Attributes + dbAutoIncrField
    End If
    tdf.Fields.Append fld
    ' Accoda oggetto TableDef.
    dbs.TableDefs.Append tdf
    dbs.TableDefs.Refresh
    If Err Then
        creaTabella = False
    Else
        creaTabella = True
    End If
End Function
Function eliminaIndice(ByVal dbs As Object, tabella As String, indice As String)
    Dim tdf As Object
    Set tdf = dbs.TableDefs(tabella)
    On Error Resume Next
    tdf.Indexes.Delete indice
    tdf.Indexes.Refresh
    On Error GoTo 0
    If Err Then
        eliminaIndice = False
    Else
        eliminaIndice = True
    End If
End Function

Function creaIndice(ByVal dbs As Object, tabella As String, indice As String, campo1 As String, _
    Optional campo2 As String, Optional campo3 As String, Optional campo4 As String, _
    Optional campo5 As String, Optional primario As Boolean = False, Optional univoco As Boolean = False) As Boolean

    Dim tdf As Object, idx As Object
    Set tdf = dbs.TableDefs(tabella)
    With tdf
        Set idx = .CreateIndex(indice)
        With idx
            .Fields.Append .CreateField(campo1)
            If campo2 <> "" Then .Fields.Append .CreateField(campo2)
            If campo3 <> "" Then .Fields.Append .CreateField(campo3)
            If campo4 <> "" Then .Fields.Append .CreateField(campo4)
            If campo5 <> "" Then .Fields.Append .CreateField(campo5)
            .IgnoreNulls = True
            If primario Then .Primary = True
            If univoco Then .Unique = True
        End With
        On Error Resume Next
        .Indexes.Append idx
        .Indexes.Refresh
        On Error GoTo 0
    End With
    If Err Then
        creaIndice = False
    Else
        creaIndice = True
    End If
End Function
Function CreaRelazione(ByVal db As Object, tabella1 As String, tabella2 As String, _
    ParamArray strCampi() As Variant) As Boolean

    On Error Resume Next
    Dim rel As Object
    Dim fld As Object
    Dim intI As Integer
    Dim strCampo
    Dim strCampoProgressivo
    Dim intCampoProgressivo As Integer

    strCampoProgressivo = Split(strCampi(0), ":")
    If UBound(strCampoProgressivo) = 2 Then
        intCampoProgressivo = strCampoProgressivo(2)
        Set rel = db.CreateRelation(tabella1 & tabella2 & intCampoProgressivo)
    Else
        'Create a new relation.
        Set rel = db.CreateRelation(tabella1 & tabella2)
    End If
    'Define its properties.
    With rel
        'Specify the primary table.
        .Table = tabella1
        'Specify the related table.
        .ForeignTable = tabella2
        'Specify attributes for cascading updates and deletes.
        .Attributes = dbRelationDeleteCascade + dbRelationUpdateCascade
        For intI = 0 To UBound(strCampi())
            strCampo = Split(strCampi(intI), ":")
            'Add the fields to the relation.
            'Field name in primary table.
            Set fld = .CreateField(strCampo(0))
            'Field name in related table.
            fld.ForeignName = strCampo(1)
            'Append the field.
            .Fields.Append fld
        Next intI

        'Repeat for other fields if a multi-field relation.
    End With

    'Save the newly defined relation to the Relations collection.
    db.Relations.Append rel

    'Clean up
    Set fld = Nothing
    Set rel = Nothing
    Set db = Nothing
    If Err > 0 Then
        CreaRelazione = False
    Else
        CreaRelazione = True
    End If
End Function
Function EliminaRelazione(ByVal db As Object, tabella1 As String, tabella2 As String) As Boolean
    Dim rel As Object

    For Each rel In db.Relations
      If (rel.Table = tabella1 And rel.ForeignTable = tabella2) Or _
         (rel.Table = tabella2 And rel.ForeignTable = tabella1) Then
           db.Relations.Delete rel.Name
      End If
    Next
    Set db = Nothing
    If Err > 0 Then
        EliminaRelazione = False
    Else
        EliminaRelazione = True
    End If
End Function
Function RinominaCampo(ByVal db As Object, strTableName As String, _
    strFieldFrom As String, _
    strFieldTo As String)

    Dim td As Object
    Dim fld As Object

    Set td = db.TableDefs(strTableName)
    Set fld = td.Fields(strFieldFrom)

    fld.Name = strFieldTo

    Set fld = Nothing
    Set td = Nothing
    Set db = Nothing
    If Err > 0 Then
        RinominaCampo = False
    Else
        RinominaCampo = True
    End If
End Function
Function CollegaTabella(strDatabaseName As String, strTableName As String, strAttachedTableName As String) As Boolean

    On Error Resume Next
    Dim db As Object
    Dim td As Object

    Set db = CurrentDb
    Set td = db.CreateTableDef(strAttachedTableName)

    td.Connect = ";Database=" & strDatabaseName
    td.SourceTableName = strTableName
    db.TableDefs.Append td

    Set td = Nothing
    Set db = Nothing
    If Err > 0 Then
        CollegaTabella = False
    Else
        CollegaTabella = True
    End If
End Function
Function aggiornaversione(ByVal dbs As Object, ver As String) As Boolean
    Dim apptitle As Object
    On Error Resume Next
    Set apptitle = dbs.CreateProperty("AppTitle", dbText)
    apptitle.Value = ver
    dbs.Properties.Append apptitle
    dbs.Properties("apptitle") = ver
    On Error GoTo 0
End Function

Function leggiVer(ByVal dbs As Object) As String
    On Error Resume Next
    If Not IsNull(dbs.Properties("apptitle")) Then leggiVer = CStr(dbs.Properties("apptitle"))
    On Error GoTo 0
End Function

Public Sub Aggiornamento(ByVal percorsoArchivio As String, ByVal Comitato As String, Optional ByVal aggiornaModello As Boolean = True)
    Dim front As Object
    Dim area As Object

    Set front = CurrentDb
    Set area = DBEngine.Workspaces(0)
    If aggiornaModello Then
        AggiornaArchivioSuDisco area, front, CurrentProject.path & "\EspMeetingmaster_ori.mdb", Comitato, True
    End If
    AggiornaArchivioSuDisco area, front, percorsoArchivio, Comitato, False
End Sub

Private Sub AggiornaArchivioSuDisco(ByVal area As Object, ByVal front As Object, ByVal Percorso As String, _
                                      ByVal Comitato As String, ByVal modello As Boolean)
    Const versioneFront As String = "DBMEETING_01_02_2027_R2"     ' MM_GG_AAAA_Rn
    Const errStruttura As Long = vbObjectError + 1850
    Dim db As Object
    Dim versione As Date
    Dim dataFront As Date
    Dim revisione As Long
    Dim revisioneFront As Long
    Dim transazione As Boolean
    Dim numErrore As Long
    Dim Dettaglio As String
    Dim backup As String                ' copia dell'archivio fatta prima dell'aggiornamento

    On Error GoTo errore
    dataFront = DataVersioneArchivio(versioneFront, revisioneFront)
    Set db = area.OpenDatabase(Percorso, False, True)
    versione = DataVersioneArchivio(leggiVer(db), revisione)
    If Not EsisteCampoArchivio(db, "MeetingAtleti", "CodiceAtleta") Then
        Err.Raise errStruttura, , "Archivio DBNuoto privo del campo MeetingAtleti.CodiceAtleta."
    End If
    db.Close
    Set db = Nothing
    If versione > dataFront Or (versione = dataFront And revisione > revisioneFront) Then
        Err.Raise errStruttura, , "L'archivio richiede un front-end più recente."
    End If
    If versione = dataFront And revisione = revisioneFront Then Exit Sub

    ' 01/01/2027 (richiesta Fabio): prima di cambiare la struttura si fa SEMPRE
    ' una copia del file, come in DBMeeting. Se la copia non riesce l'archivio
    ' non viene toccato.
    backup = CopiaPrimaDiAggiornare(area, Percorso)
    Set db = area.OpenDatabase(Percorso, True, False)
    area.BeginTrans
    transazione = True
    ' Rilegge la versione nella sessione che può scrivere.
    versione = DataVersioneArchivio(leggiVer(db), revisione)
    If versione > dataFront Or (versione = dataFront And revisione > revisioneFront) Then Err.Raise errStruttura, , "L'archivio richiede un front-end più recente."
    If versione < dataFront Or revisione < revisioneFront Then
        If modello Then
            AggiornaStoricoModello db, versione
        Else
            AggiornaStoricoArchivio db, versione, Comitato, front
        End If
        If versione < #11/20/2026# Then AggiornaSchemaCodiceAtleta db, modello
        If versione < #11/20/2026# Or (versione = #11/20/2026# And revisione < 2) Then
            EliminaCampoSchemaAtleta db, "Allineato"
        End If
        DismettiGruppiManifestazione db
        AllineaCampiIscrizione db, modello
        ' 26/12/2026: tabelle delle classifiche combinate a punti. Solo negli
        ' archivi di gara: il modello EspMeetingmaster_ori non le trasferisce.
        If Not modello Then CreaClassificheCombinate db
        ' 01/01/2027: tabella dei carichi CSV delle iscrizioni (modCarichiIscrizioni).
        ' Anche questa solo negli archivi di gara: i carichi non si esportano.
        If Not modello Then CarichiCreaStruttura db
        area.CommitTrans
        transazione = False

        ' Seconda parte (02/01/2027, errore 3211 "impossibile bloccare la tabella
        ' MeetingIscrizioni"): le righe qui sopra toccano gia' MeetingIscrizioni
        ' dentro la transazione, e finche' questa e' aperta il motore non lascia
        ' aggiungere altri campi alla stessa tabella. Si conclude quindi la prima
        ' parte, si chiude e si riapre l'archivio e solo allora si aggiunge il
        ' campo, fuori da ogni transazione.
        ' La versione si scrive per ultima: se qualcosa non riesce l'archivio
        ' resta alla versione vecchia e al prossimo avvio si riprova. Ogni passo
        ' controlla che cosa manca, quindi ripeterlo non fa danni.
        ' REGOLA: i campi nuovi delle prossime revisioni vanno aggiunti QUI.
        db.Close
        Set db = Nothing
        Set db = area.OpenDatabase(Percorso, True, False)
        ' 02/01/2027 (R2): precisazione della squalifica, campo NotaSqualifica di
        ' MeetingIscrizioni, nel modello e negli archivi (modNotaSqualifica).
        If CreaCampoNotaSqualifica(db) Then RegistraEvento "Utility.AggiornaArchivioSuDisco", "Campo aggiunto: MeetingIscrizioni.NotaSqualifica - " & Percorso

        area.BeginTrans
        transazione = True
        ' 02/01/2027 (tracciato FIN Rev. 6): i ritirati non sono piu' un esito a
        ' parte (EsitoGara 4) ma una squalifica, EsitoGara 3 con codice 9.
        RegistraEvento "Utility.AggiornaArchivioSuDisco", "Ritirati convertiti in squalifiche: " & _
            ConvertiRitirati(db, 4) & " - " & Percorso
        ScriviVersioneArchivio db, versioneFront
    End If
    area.CommitTrans
    transazione = False
    db.Close
    RegistraEvento "Utility.AggiornaArchivioSuDisco", "Archivio aggiornato a " & versioneFront & ": " & Percorso & _
        " - copia precedente: " & backup
    Exit Sub

errore:
    numErrore = Err.Number
    Dettaglio = Err.Description
    On Error Resume Next
    If transazione Then area.Rollback
    If Not db Is Nothing Then db.Close
    If Len(backup) > 0 Then Dettaglio = Dettaglio & vbCrLf & "Copia precedente: " & backup
    RegistraEvento "Utility.AggiornaArchivioSuDisco", "Errore " & numErrore & ": " & Percorso & " " & Dettaglio
    On Error GoTo 0
    Err.Raise numErrore, "Aggiornamento", Percorso & vbCrLf & Dettaglio
End Sub

' -----------------------------------------------------------------------------
' CopiaPrimaDiAggiornare (01/01/2027)
'   Copia l'archivio nella sua stessa cartella e restituisce il percorso della
'   copia:  MeetingDatiFin.mdb.PrimaAggStruttura_AAAAMMGG_hhmmss.mdb
'   Si apre prima il file in modo esclusivo e lo si richiude: se un'altra
'   postazione lo sta usando ci si ferma qui, senza lasciare copie inutili o
'   fatte a meta' di una scrittura.
'   Le copie nascono solo quando cambia la struttura e non si cancellano da
'   sole: quando la versione nuova e' collaudata si possono eliminare a mano.
'   PER TORNARE INDIETRO: chiudere il programma su tutte le postazioni, mettere
'   da parte l'archivio, rinominare la copia con il nome originale e usare il
'   Master.mdb precedente (quello nuovo aggiornerebbe di nuovo l'archivio).
' -----------------------------------------------------------------------------
Private Function CopiaPrimaDiAggiornare(ByVal area As Object, ByVal Percorso As String) As String
    Dim db As Object, fs As Object, copia As String
    Set db = area.OpenDatabase(Percorso, True, False)
    db.Close
    Set db = Nothing
    Set fs = CreateObject("Scripting.FileSystemObject")
    copia = Percorso & ".PrimaAggStruttura_" & Format$(Now, "yyyymmdd_hhnnss") & ".mdb"
    fs.CopyFile Percorso, copia, False
    CopiaPrimaDiAggiornare = copia
End Function

Private Sub AggiornaSchemaCodiceAtleta(ByVal db As Object, ByVal modello As Boolean)
    If Not modello Then CompletaRelazioniAtletiStaffette db
    EliminaCampoSchemaAtleta db, "ProgressivoAtleta"
End Sub

Private Sub EliminaCampoSchemaAtleta(ByVal db As Object, ByVal campoObsoleto As String)
    If EsisteCampoArchivio(db, "MeetingAtleti", campoObsoleto) Then
        db.Execute "ALTER TABLE [MeetingAtleti] DROP COLUMN [" & campoObsoleto & "]", DbFailOnError
        db.TableDefs("MeetingAtleti").Fields.Refresh
    End If
    If EsisteCampoArchivio(db, "MeetingAtleti", campoObsoleto) Then
        Err.Raise vbObjectError + 1850, , "Il campo " & campoObsoleto & " è ancora presente."
    End If
End Sub

Private Sub DismettiGruppiManifestazione(ByVal db As Object)
    Dim Nome As Variant
    Dim tabella As String
    Dim relazione As Object
    Dim indice As Long
    Dim ritirata As String

    For Each Nome In Array("SocietàGruppi", "DefGruppiPerLocalità")
        ritirata = CStr(Nome)
        If EsisteTabellaGruppiDaDismettere(db, ritirata) Then
            For indice = db.Relations.Count - 1 To 0 Step -1
                Set relazione = db.Relations(indice)
                If StrComp(relazione.Table, ritirata, vbTextCompare) = 0 Or _
                   StrComp(relazione.ForeignTable, ritirata, vbTextCompare) = 0 Then
                    db.Relations.Delete relazione.Name
                End If
            Next
            Set relazione = Nothing
            db.Execute "DROP TABLE [" & ritirata & "]", DbFailOnError
        End If
    Next

    For Each Nome In Array("ClassificaSocietà", "LocalitàTurni", "MeetingIscritti", "Staffette")
        tabella = CStr(Nome)
        If EsisteTabellaGruppiDaDismettere(db, tabella) Then
            If EsisteCampoArchivio(db, tabella, "Gruppo") Then
                db.Execute "ALTER TABLE [" & tabella & "] DROP COLUMN [Gruppo]", DbFailOnError
                db.TableDefs(tabella).Fields.Refresh
                If EsisteCampoArchivio(db, tabella, "Gruppo") Then
                    Err.Raise vbObjectError + 1881, , tabella & ".Gruppo è ancora presente."
                End If
            End If
        End If
    Next
End Sub

' -----------------------------------------------------------------------------
' CreaClassificheCombinate (26/12/2026)
'   Tabelle delle classifiche combinate a punti (modClassificheCombinate):
'     ClassificheCombinate      una riga per definizione, al massimo 5 per
'                               manifestazione. Chiave IdLocalità + Numero.
'     ClassificheCombinateGare  le gare da sommare. Chiave IdLocalità +
'                               Numero + IdGara (una gara compare una volta
'                               sola nella stessa definizione).
'   Relazioni con integrita' referenziale, a catena: cancellando la
'   manifestazione spariscono le sue definizioni, cancellando la definizione
'   spariscono le sue gare; IdGara deve esistere in Distanze.
'   Si puo' rilanciare: crea solo quello che manca. Se qualcosa non riesce
'   l'errore annulla tutto l'aggiornamento dell'archivio (transazione in
'   AggiornaArchivioSuDisco) e la versione resta quella di prima.
' -----------------------------------------------------------------------------
Private Sub CreaClassificheCombinate(ByVal db As Object)
    If Not EsisteTabellaGruppiDaDismettere(db, "ClassificheCombinate") Then
        db.Execute "CREATE TABLE [ClassificheCombinate] ([IdLocalità] LONG NOT NULL, [Numero] SHORT NOT NULL, " & _
            "[Descrizione] TEXT(100) NOT NULL, [Sesso] TEXT(1) NOT NULL, [AtletiDaStampare] SHORT NOT NULL, " & _
            "[Pubblicata] YESNO, CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Numero]))", DbFailOnError
        db.TableDefs.Refresh
    End If
    ' Valori iniziali e regole di validita': valgono anche per chi scrive
    ' nella tabella senza passare dalla maschera.
    With db.TableDefs("ClassificheCombinate")
        .Fields("Numero").ValidationRule = "Between 1 And 5"
        .Fields("Numero").ValidationText = "Le classifiche combinate sono al massimo 5 per manifestazione."
        .Fields("Descrizione").AllowZeroLength = False
        .Fields("Sesso").DefaultValue = """E"""
        .Fields("Sesso").ValidationRule = "In ('E','F','M')"
        .Fields("Sesso").ValidationText = "Sesso: E = entrambi, F = femmine, M = maschi."
        .Fields("AtletiDaStampare").DefaultValue = "3"
        .Fields("AtletiDaStampare").ValidationRule = ">0"
        .Fields("AtletiDaStampare").ValidationText = "Indicare quanti atleti stampare (almeno 1)."
        .Fields("Pubblicata").DefaultValue = "No"
    End With

    If Not EsisteTabellaGruppiDaDismettere(db, "ClassificheCombinateGare") Then
        db.Execute "CREATE TABLE [ClassificheCombinateGare] ([IdLocalità] LONG NOT NULL, [Numero] SHORT NOT NULL, " & _
            "[IdGara] TEXT(7) NOT NULL, CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Numero], [IdGara]))", DbFailOnError
        db.TableDefs.Refresh
    End If

    Call CreaRelazioneStorica(db, "Località", "ClassificheCombinate", "IdLocalità:IdLocalità")
    Call CreaRelazioneStorica(db, "ClassificheCombinate", "ClassificheCombinateGare", "IdLocalità:IdLocalità", "Numero:Numero")
    Call CreaRelazioneStorica(db, "Distanze", "ClassificheCombinateGare", "IdGara:IdGara")
End Sub

Private Function EsisteTabellaGruppiDaDismettere(ByVal db As Object, ByVal Nome As String) As Boolean
    Dim td As Object
    For Each td In db.TableDefs
        If td.Name = Nome Then
            EsisteTabellaGruppiDaDismettere = True
            Exit Function
        End If
    Next
End Function

Private Function DataVersioneArchivio(ByVal Titolo As String, ByRef revisione As Long) As Date
    Dim suffisso As String
    Dim mese As Long
    Dim giorno As Long
    Dim anno As Long
    Dim dataLetta As Date
    Dim separatore As Long
    Dim numeroRevisione As String

    revisione = 1
    If Len(Titolo) = 0 Or LCase$(Right$(Titolo, 1)) = "i" Then
        DataVersioneArchivio = #1/1/1900#
        Exit Function
    End If
    separatore = InStrRev(Titolo, "_R", -1, vbTextCompare)
    If separatore > 10 Then
        numeroRevisione = mID$(Titolo, separatore + 2)
        If Len(numeroRevisione) = 0 Or Len(numeroRevisione) > 4 Or numeroRevisione Like "*[!0-9]*" Then
            Err.Raise vbObjectError + 1851, , "Revisione archivio non riconosciuta: " & Titolo
        End If
        revisione = CLng(numeroRevisione)
        If revisione < 1 Then Err.Raise vbObjectError + 1851, , "Revisione archivio non valida: " & Titolo
        Titolo = Left$(Titolo, separatore - 1)
    End If
    suffisso = Right$(Titolo, 10)
    If Not (suffisso Like "##_##_####") Then
        Err.Raise vbObjectError + 1851, , "Versione archivio non riconosciuta: " & Titolo
    End If
    mese = CLng(Left$(suffisso, 2))
    giorno = CLng(mID$(suffisso, 4, 2))
    anno = CLng(Right$(suffisso, 4))
    dataLetta = DateSerial(anno, mese, giorno)
    If Year(dataLetta) <> anno Or Month(dataLetta) <> mese Or Day(dataLetta) <> giorno Then
        Err.Raise vbObjectError + 1851, , "Data di versione non valida: " & Titolo
    End If
    DataVersioneArchivio = dataLetta
End Function

Private Sub ScriviVersioneArchivio(ByVal db As Object, ByVal versione As String)
    Dim proprieta As Object

    For Each proprieta In db.Properties
        If StrComp(proprieta.Name, "AppTitle", vbTextCompare) = 0 Then
            proprieta.Value = versione
            Exit Sub
        End If
    Next
    Set proprieta = db.CreateProperty("AppTitle", dbText, versione)
    db.Properties.Append proprieta
End Sub

Private Function EsisteCampoArchivio(ByVal db As Object, ByVal tabella As String, ByVal campo As String) As Boolean
    Dim fld As Object
    For Each fld In db.TableDefs(tabella).Fields
        If StrComp(fld.Name, campo, vbTextCompare) = 0 Then
            EsisteCampoArchivio = True
            Exit Function
        End If
    Next
End Function

Private Function AggiungiCampoStorico(ByVal db As Object, ByVal tabella As String, ByVal campo As String, _
                                       ByVal Tipo As Integer, Optional ByVal dimensioni As Long, _
                                       Optional ByVal incrementa As Boolean = False, _
                                       Optional ByVal valore As Variant, Optional ByVal descr As String = "@") As Boolean
    If EsisteCampoArchivio(db, tabella, campo) Then Exit Function
    If IsMissing(valore) Then
        Call aggiungiCampo(db, tabella, campo, Tipo, dimensioni, incrementa, , descr)
    Else
        Call aggiungiCampo(db, tabella, campo, Tipo, dimensioni, incrementa, valore, descr)
    End If
    db.TableDefs(tabella).Fields.Refresh
    If Not EsisteCampoArchivio(db, tabella, campo) Then
        Err.Raise vbObjectError + 1852, , "Impossibile aggiungere " & tabella & "." & campo
    End If
    AggiungiCampoStorico = True
End Function

Private Sub CompletaRelazioniAtletiStaffette(ByVal db As Object)
    Dim Posizione As Long
    Dim campo As String
    Dim relazione As Object
    Dim campoRelazione As Object
    Dim presente As Boolean
    Dim rs As Object

    For Posizione = 1 To 4
        campo = "CodiceAtleta" & Posizione
        presente = False
        For Each relazione In db.Relations
            If relazione.Table = "MeetingAtleti" And relazione.ForeignTable = "Staffette" Then
                If relazione.Fields.Count = 1 Then
                    If relazione.Fields(0).Name = "CodiceAtleta" And relazione.Fields(0).ForeignName = campo Then
                        If (relazione.Attributes And dbRelationUpdateCascade) = 0 Or _
                           (relazione.Attributes And dbRelationDontEnforce) <> 0 Then
                            Err.Raise vbObjectError + 1853, , "Relazione staffetta senza aggiornamento a catena: " & campo
                        End If
                        presente = True
                        Exit For
                    End If
                End If
            End If
        Next
        If Not presente Then
            Set rs = db.OpenRecordset("SELECT TOP 1 S.[" & campo & "] FROM [Staffette] AS S " & _
                "LEFT JOIN [MeetingAtleti] AS A ON S.[" & campo & "]=A.[CodiceAtleta] " & _
                "WHERE S.[" & campo & "] Is Not Null AND A.[CodiceAtleta] Is Null", dbOpenSnapshot)
            If Not rs.EOF Then
                rs.Close
                Err.Raise vbObjectError + 1854, , "Esistono staffettisti senza anagrafica in Staffette." & campo
            End If
            rs.Close
            Set relazione = db.CreateRelation("FK_Staffette_" & campo, "MeetingAtleti", "Staffette", dbRelationUpdateCascade)
            Set campoRelazione = relazione.CreateField("CodiceAtleta")
            campoRelazione.ForeignName = campo
            relazione.Fields.Append campoRelazione
            db.Relations.Append relazione
        End If
    Next
End Sub

Private Sub ApplicaCodiciDistanze(ByVal db As Object, ByVal front As Object)
    Dim rs As Object
    Dim qry As Object

    Set rs = front.OpenRecordset("DistanzeAggCodiciFin", dbOpenSnapshot)
    Set qry = db.CreateQueryDef("", "PARAMETERS pGara Long, pCodice Text(2);" & _
              " UPDATE [Distanze] SET [CodiceFin]=pCodice WHERE [IdGara]=pGara")
    Do While Not rs.EOF
        qry.Parameters("pGara").Value = rs.Fields("IdGara").Value
        qry.Parameters("pCodice").Value = rs.Fields("CodiceFin").Value
        qry.Execute DbFailOnError
        rs.MoveNext
    Loop
    qry.Close
    rs.Close
End Sub

Private Sub AccodaRegioniStoriche(ByVal db As Object, ByVal front As Object)
    db.Execute "INSERT INTO [Regioni] SELECT R.* FROM [RegioniAggiunte] AS R IN '" & _
               Replace(front.Name, "'", "''") & "' WHERE NOT EXISTS " & _
               "(SELECT * FROM [Regioni] AS D WHERE D.[Codice]=R.[Codice])", DbFailOnError
End Sub

Private Sub AccodaCorsieStoriche(ByVal db As Object, ByVal front As Object)
    db.Execute "INSERT INTO [AssegnazioneCorsieDueAtleti] ([NumPartenti],[NumCorsie],[Ordine],[Corsia]) " & _
               "SELECT A.[NumPartenti],A.[NumCorsie],A.[Ordine],A.[Corsia] FROM [AssegnazioneCorsieDueAtletiIniziale] AS A IN '" & _
               Replace(front.Name, "'", "''") & "' WHERE NOT EXISTS (SELECT * FROM [AssegnazioneCorsieDueAtleti] AS D " & _
               "WHERE D.[NumPartenti]=A.[NumPartenti] AND D.[NumCorsie]=A.[NumCorsie] AND D.[Ordine]=A.[Ordine])", DbFailOnError
End Sub

Private Sub RinominaCampoStorico(ByVal db As Object, ByVal tabella As String, ByVal Precedente As String, ByVal corrente As String)
    If EsisteCampoArchivio(db, tabella, corrente) Then Exit Sub
    Call RinominaCampo(db, tabella, Precedente, corrente)
    db.TableDefs(tabella).Fields.Refresh
    If Not EsisteCampoArchivio(db, tabella, corrente) Then
        Err.Raise vbObjectError + 1859, , "Campo non rinominato: " & tabella & "." & Precedente
    End If
End Sub

Private Sub CreaIndiceStorico(ByVal db As Object, ByVal tabella As String, ByVal Nome As String, ByVal campo1 As String, _
                              Optional ByVal campo2 As String, Optional ByVal campo3 As String, Optional ByVal campo4 As String, _
                              Optional ByVal campo5 As String, Optional ByVal primario As Boolean = False, _
                              Optional ByVal univoco As Boolean = False)
    Dim idx As Object
    Dim campo As Variant
    Dim i As Long

    Call creaIndice(db, tabella, Nome, campo1, campo2, campo3, campo4, campo5, primario, univoco)
    Set idx = db.TableDefs(tabella).Indexes(Nome)
    For Each campo In Array(campo1, campo2, campo3, campo4, campo5)
        If Len(campo) > 0 Then
            If StrComp(idx.Fields(i).Name, CStr(campo), vbTextCompare) <> 0 Then
                Err.Raise vbObjectError + 1860, , "Indice inatteso: " & tabella & "." & Nome
            End If
            i = i + 1
        End If
    Next
    If i <> idx.Fields.Count Or (primario And Not idx.Primary) Or (univoco And Not idx.Unique) Then
        Err.Raise vbObjectError + 1860, , "Indice inatteso: " & tabella & "." & Nome
    End If
End Sub

Private Function CreaRelazioneStorica(ByVal db As Object, ByVal padre As String, ByVal figlia As String, _
                                       ParamArray campi() As Variant) As Boolean
    Dim rel As Object
    Dim fld As Object
    Dim Nome As String
    Dim parti() As String
    Dim i As Long
    Dim uguale As Boolean

    For Each rel In db.Relations
        If rel.Table = padre And rel.ForeignTable = figlia And rel.Fields.Count = UBound(campi) + 1 Then
            uguale = True
            For i = 0 To UBound(campi)
                parti = Split(CStr(campi(i)), ":")
                If rel.Fields(i).Name <> parti(0) Or rel.Fields(i).ForeignName <> parti(1) Then uguale = False
            Next
            If uguale Then
                If (rel.Attributes And dbRelationUpdateCascade) = 0 Or (rel.Attributes And dbRelationDontEnforce) <> 0 Then
                    Err.Raise vbObjectError + 1861, , "Relazione storica senza aggiornamento a catena: " & rel.Name
                End If
                Exit Function
            End If
        End If
    Next

    Nome = padre & figlia
    parti = Split(CStr(campi(0)), ":")
    If UBound(parti) = 2 Then Nome = Nome & parti(2)
    Set rel = db.CreateRelation(Nome, padre, figlia, dbRelationDeleteCascade + dbRelationUpdateCascade)
    For i = 0 To UBound(campi)
        parti = Split(CStr(campi(i)), ":")
        Set fld = rel.CreateField(parti(0))
        fld.ForeignName = parti(1)
        rel.Fields.Append fld
    Next
    db.Relations.Append rel
    CreaRelazioneStorica = True
End Function

Private Sub AggiornaStoricoArchivio(ByVal db As Object, ByVal DataVersione As Date, ByVal Comitato As String, ByVal front As Object)
    Dim risposta As Boolean
    If DataVersione < #1/1/2008# Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "FlagPunti", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "Località", "Internazionale", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Distanze", "DescEng", dbText, 50)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PrimatoCat", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Meetingiscrizioni", "PrimatoPrec", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PiazzamentoVeterani", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "Veterano", dbBoolean, , , 0)
        risposta = ModificaCampo_valoreiniziale(db, "MeetingIscrizioni", "Primato", 0)
        risposta = AggiungiCampoStorico(db, "Vasca", "VascaEng", dbText, 20)
        risposta = AggiungiCampoStorico(db, "Sesso", "DescSessoEng", dbText, 10)
        risposta = AggiungiCampoStorico(db, "DescSesso", "DescSessoEng", dbText, 10)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "IdCombinata", dbInteger, , , 0)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.IdCombinata = 0", DbFailOnError
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "TempoCombinata", dbSingle, , , 0)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.TempoCombinata = 0", DbFailOnError
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Penalita", dbInteger, , , 0)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.Penalita = 0", DbFailOnError
        CreaIndiceStorico db, "MeetingIscrizioni", "IdCombinata", "IdCombinata"
        risposta = creaTabella(db, "DefCombinata")
        risposta = AggiungiCampoStorico(db, "DefCombinata", "IdLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "DefCombinata", "IdGara", dbText, 7)
        risposta = AggiungiCampoStorico(db, "DefCombinata", "IdCombinata", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "DefCombinata", "Penalita", dbInteger, , , 0)
        CreaIndiceStorico db, "DefCombinata", "PrimaryKey", "IdLocalità", "IdGara", , , , True, True
        CreaIndiceStorico db, "DefCombinata", "IdLocalità", "IdLocalità"
        risposta = CreaRelazioneStorica(db, "Località", "DefCombinata", "IdLocalità:IdLocalità")
        risposta = AggiungiCampoStorico(db, "Punteggi", "PuntiCombinata", dbInteger, , , 0)
        risposta = modificaCampo(db, "MeetingIscrizioni", "TempoGara", "REAL")
        risposta = creaTabella(db, "Combinata")
        risposta = AggiungiCampoStorico(db, "Combinata", "IdCombinata", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Combinata", "CodiceAtleta", dbText, 10)
        risposta = AggiungiCampoStorico(db, "Combinata", "TempoCombinata", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "Combinata", "ClCombinata", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Combinata", "ClAssolutaCombinata", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Combinata", "PunteggioCombinata", dbSingle, , , 0)
        CreaIndiceStorico db, "Combinata", "IdLocalità", "IdLocalità"
        CreaIndiceStorico db, "Combinata", "PrimaryKey", "IdCombinata", "IdLocalità", "IdAtleta", , , True, True
        risposta = CreaRelazioneStorica(db, "Località", "Combinata", "IdLocalità:IdLocalità")
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "Combinata", "CodiceAtleta:CodiceAtleta")
        risposta = CreaRelazioneStorica(db, "MeetingIscritti", "Combinata", "CodiceAtleta:CodiceAtleta", "IdLocalità:IdLocalità")
        risposta = AggiungiCampoStorico(db, "Località", "PunteggioMinimoCombinata", dbInteger, , , 0)
        db.Execute "UPDATE Località SET Località.PunteggioMinimoCombinata = 0", DbFailOnError
        risposta = creaTabella(db, "DescIdCombinata")
        risposta = AggiungiCampoStorico(db, "DescIdCombinata", "IdLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "DescIdCombinata", "IdCombinata", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "DescIdCombinata", "DescIdCombinata", dbText, 50)
        CreaIndiceStorico db, "DescIdCombinata", "IdLocalità", "IdLocalità"
        CreaIndiceStorico db, "DescIdCombinata", "PrimaryKey", "IdLocalità", "IdCombinata", , , , True, True
        risposta = CreaRelazioneStorica(db, "Località", "DescIdCombinata", "IdLocalità:IdLocalità")
    End If
    If DataVersione < #1/10/2009# Then
        risposta = AggiungiCampoStorico(db, "Località", "TipoPunteggio", dbInteger, , , 1)
        risposta = AggiungiCampoStorico(db, "Staffette", "PuntiTab", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "DescIdCombinata", "IdGaraPunteggio", dbText, 10)
        risposta = AggiungiCampoStorico(db, "Staffette", "DescStaffettone", dbText, 255)
        risposta = AggiungiCampoStorico(db, "DescIdCombinata", "IdVascaPunteggio", dbInteger, , , 25)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "FlagPunteggio", dbBoolean, , , -1)
        db.Execute "UPDATE GareLocalità SET GareLocalità.FlagPunteggio = True", DbFailOnError
    End If
    If DataVersione < #5/3/2010# Then
        risposta = AggiungiCampoStorico(db, "Località", "IdLocalitàOld", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "IdGaraLocalitàOld", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "CodiceAtletaOld", dbText, 10)
        CreaIndiceStorico db, "MeetingAtleti", "CodiceAtletaOld", "CodiceAtletaOld"
    End If
    If DataVersione < #5/5/2010# Then
        risposta = AggiungiCampoStorico(db, "Località", "AnnoFuoriGara", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "AnnoFuoriGaraOld", dbInteger, , , 0)
        risposta = creaTabella(db, "ParametriLoc")
        risposta = AggiungiCampoStorico(db, "ParametriLoc", "Regione", dbText, 3)
    End If
    If DataVersione < #6/8/2010# Then
        risposta = creaTabella(db, "TempiRecord", "Idrecord", True)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "IdLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Cat", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Gara", dbText, 15)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Sesso", dbText, 1)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "TempoRecord", dbSingle, , , 0)
        risposta = creaTabella(db, "TempiRecordAtleti", "IdLocalità", True)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "IdRecord", dbLong, , , 0)
        CreaIndiceStorico db, "TempiRecordAtleti", "IdRecord", "IdRecord"
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Atleta", dbText, 50)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Societa", dbText, 50)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "AnnoRif", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "AnnoRif", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "IdRecord", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "GestioneRecord", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "IdRecord", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#11/15/2010#) Then
        risposta = AggiungiCampoStorico(db, "Località", "ClassificaVeterani", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "BatteriaInRisultati", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/20/2011#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Assente", dbBoolean, , , 0)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.Trasferito = False", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#1/27/2011#) Then
        risposta = eliminaCampo(db, "MeetingIscrizioni", "Arrotonda")
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Arrotonda", dbBoolean, , , -1)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.Arrotonda = true", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#2/10/2011#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "AssegnaCorsia", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "CodiceRegione", dbText, 3)
        risposta = AggiungiCampoStorico(db, "Società", "CodProgrSocietà", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "Società", "CodRegSocietà", dbText, 3, , "TOS")
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.AssegnaCorsia = False", DbFailOnError
        db.Execute "UPDATE Società SET Società.CodProgrSocietà = 0 WHERE Società.CodProgrSocietà Is Null", DbFailOnError
        db.Execute "UPDATE Società SET Società.CodRegSocietà = Società.Regione WHERE Società.CodRegSocietà="""" Or Società.CodRegSocietà Is Null", DbFailOnError
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "SerieCrono", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "ProgressivoCronologico", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/2/2011#) Then
        risposta = eliminaCampo(db, "MeetingIscrizioni", "Batteria")
        risposta = eliminaCampo(db, "GareLocalità", "CategoriaI")
        risposta = eliminaCampo(db, "GareLocalità", "CategoriaF")
    End If
    If CLng(DataVersione) < CLng(#5/1/2011#) Then
        RinominaCampoStorico db, "MeetingIscrizioni", "Assente", "GaraAssente"
    End If
    If CLng(DataVersione) < CLng(#2/3/2012#) Then
        risposta = eliminaCampo(db, "Località", "Sigla")
        risposta = AggiungiCampoStorico(db, "Località", "LimiteGareClMSocieta", dbInteger, , , 10000)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteGareClFSocieta", dbInteger, , , 10000)
        risposta = AggiungiCampoStorico(db, "Località", "EscludiOrgSocieta", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "ClassificaSocietà", "NumGare", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/3/2012#) Then
        risposta = AggiungiCampoStorico(db, "Categorie", "Sesso", dbText, 1, , "Z")
        db.Execute "UPDATE Categorie SET Categorie.Sesso = ""Z""", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#5/15/2012#) Then
        risposta = modificaCampo(db, "TipoCampionato", "DescCampionato", "Text", 50)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "RecordMO", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "RecordEU", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "RecordIT", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "NumPassaggi", dbInteger, , , 1)
        risposta = AggiungiCampoStorico(db, "Passaggi", "Parziale", dbText, 10)
    End If
    If CLng(DataVersione) < CLng(#5/20/2012#) Then
        risposta = eliminaCampo(db, "MeetingIscritti", "RecordCartellino")
        risposta = eliminaCampo(db, "MeetingIscritti", "IdAtleta")
        risposta = eliminaCampo(db, "MeetingIscritti", "VincoloTurno")
        risposta = eliminaCampo(db, "MeetingIscritti", "IdIscritti")
    End If
    If CLng(DataVersione) < CLng(#1/21/2013#) Then
        risposta = AggiungiCampoStorico(db, "Località", "coefficientePunti", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/1/2013#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscritti", "RecordCartellino", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/20/2013#) Then
        risposta = AggiungiCampoStorico(db, "Località", "LimitePerformance", dbInteger, , , 20)
        risposta = AggiungiCampoStorico(db, "Località", "FlagClassificaRegione", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PiazzamentoRegione", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#12/22/2013#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "OrdineTempoIscrizione", dbInteger, , , 0)
        risposta = eliminaCampo(db, "Società", "Responsabile")
        risposta = eliminaCampo(db, "Società", "Presso")
        risposta = eliminaCampo(db, "Società", "RecapitoResp")
        risposta = eliminaCampo(db, "Società", "TelefonoResp")
        risposta = eliminaCampo(db, "Società", "FaxResp")
        risposta = eliminaCampo(db, "Società", "EmailResp")
        risposta = AggiungiCampoStorico(db, "Società", "CodSocietàOld", dbText, 10)
        risposta = AggiungiCampoStorico(db, "Società", "DescRicevuta", dbText, 50)
        risposta = AggiungiCampoStorico(db, "Ricevute", "DescRicevuta", dbText, 50)
        db.Execute "UPDATE Società SET Società.DescRicevuta = Società.Società", DbFailOnError
        db.Execute "UPDATE Ricevute SET Ricevute.DescRicevuta = Ricevute.Società", DbFailOnError
        risposta = creaTabella(db, "Configurazioni")
        risposta = AggiungiCampoStorico(db, "Configurazioni", "TestoFissoRicevuta", dbText, 255)
        risposta = AggiungiCampoStorico(db, "Ricevute", "Progressivo", dbInteger, , , 0)
        db.Execute "UPDATE Configurazioni SET Configurazioni.TestoFissoRicevuta = ""Operazione non soggetta a IVA ai sensi dell'art.4 c.4 DPR 633/72 e successive modifiche""", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#12/23/2013#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "Corsia", dbInteger, , , 99)
        risposta = AggiungiCampoStorico(db, "Staffette", "Serie", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SerieCrono", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#2/25/2014#) Then
        risposta = creaTabella(db, "DescPassaggiAustraliana")
        risposta = AggiungiCampoStorico(db, "DescPassaggiAustraliana", "IdGaraLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "DescPassaggiAustraliana", "NumPassaggio", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "DescPassaggiAustraliana", "DescPassaggio", dbText, 10)
        CreaIndiceStorico db, "DescPassaggiAustraliana", "PrimaryKey", "IdGaraLocalità", "NumPassaggio", , , , True, True
        risposta = CreaRelazioneStorica(db, "GareLocalità", "DescPassaggiAustraliana", "IdGaraLocalità:IdGaraLocalità")
    End If
    If CLng(DataVersione) < CLng(#2/26/2014#) Then
        db.Execute "UPDATE Località SET Località.DescClassificaPunti = IIf([DescClassificaPunti]<>"""",[DescClassificaPunti],""A Punti""), Località.DescClassificaPunti2 = IIf([DescClassificaPunti2]<>"""",[DescClassificaPunti2],""A Punti""), Località.DescClassificaPuntiTabellari = IIf([DescClassificaPuntiTabellari]<>"""",[DescClassificaPuntiTabellari],""Puntenteggio Tabellare"");", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#5/31/2014#) Then
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Localita", dbText, 50)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "DataRif", dbDate)
    End If
    If CLng(DataVersione) < CLng(#10/28/2014#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "RecordValido", dbInteger, , , -1)
        risposta = EliminaRelazione(db, "GareLocalità", "Passaggi")
        risposta = CreaRelazioneStorica(db, "GareLocalità", "Passaggi", "IdGaraLocalità:IdGaraLocalità")
        risposta = EliminaRelazione(db, "GareLocalità", "DescPassaggiAustraliana")
        risposta = CreaRelazioneStorica(db, "GareLocalità", "DescPassaggiAustraliana", "IdGaraLocalità:IdGaraLocalità")
    End If
    If CLng(DataVersione) < CLng(#11/28/2014#) Then
        risposta = AggiungiCampoStorico(db, "Categorie", "EtaStaffetta", dbInteger)
    End If
    If CLng(DataVersione) < CLng(#2/8/2015#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "OnLine", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#2/19/2015#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "AssegnaCorsia", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "GaraAssente", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#2/23/2015#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "TipoCrono", dbText, 1, , "A")
    End If
    If CLng(DataVersione) < CLng(#2/28/2015#) Then
        risposta = AggiungiCampoStorico(db, "Località", "LimiteSingolaGara", dbBoolean, , , 0)
        risposta = ModificaCampo_valoreiniziale(db, "Località", "LimiteGareClMSocieta", 1000)
        risposta = ModificaCampo_valoreiniziale(db, "Località", "LimiteGareClFSocieta", 1000)
    End If
    If CLng(DataVersione) < CLng(#6/8/2015#) Then
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Atleti", dbText, 100)
    End If
    If CLng(DataVersione) < CLng(#10/30/2015#) Then
        risposta = AggiungiCampoStorico(db, "Passaggi", "Registrazione", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#11/22/2015#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Corsie", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/31/2016#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "ClassificaPerAnno", dbBoolean, , , -1)
    End If
    If CLng(DataVersione) < CLng(#3/10/2016#) Then
        risposta = AggiungiCampoStorico(db, "Località", "PuntiCombinataComePunti", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteGaraCat", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/21/2016#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Livello", dbText, 1, , "D")
        db.Execute "UPDATE GareLocalità SET GareLocalità.Livello = ""D""", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#4/22/2016#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "IdGaraDest", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/30/2016#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PuntiValidiClSocietà", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PuntiValidiClSocietàPerformance", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "Località", "MaxGareAtleta", dbInteger, , , 10)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.PuntiValidiClSocietà = True", DbFailOnError
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.PuntiValidiClSocietàPerformance = True", DbFailOnError
        db.Execute "UPDATE Località SET Località.MaxGareAtleta = 10", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#6/6/2016#) Then
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Vasca", dbInteger, , , 50)
        risposta = EliminaRelazione(db, "Località", "TempiRecord")
        risposta = modificaCampo(db, "TempiRecord", "IdLocalità", "Long")
        risposta = CreaRelazioneStorica(db, "Località", "TempiRecordAtleti", "IdLocalità:IdLocalità")
        risposta = CreaRelazioneStorica(db, "Località", "TempiRecord", "IdLocalità:IdLocalità")
    End If
    If CLng(DataVersione) < CLng(#10/2/2016#) Then
        risposta = AggiungiCampoStorico(db, "Passaggi", "NumPassaggio", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Passaggi", "UltimoPassaggio", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Passaggi", "PassaggioPost", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteStaffetteClMSocieta", dbInteger, , , 1000)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteStaffetteClFSocieta", dbInteger, , , 1000)
    End If
    If CLng(DataVersione) < CLng(#12/3/2016#) Then
        db.Execute "UPDATE Categorie SET Categorie.ClassificaPerAnno = 13 WHERE (((Categorie.TipoAtleta)=""A"") AND ((Categorie.Categoria)=""S"")) WITH OWNERACCESS OPTION", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#11/3/2017#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "giovanissimi", dbBoolean, , , 0)
        db.Execute "UPDATE GareLocalità SET GareLocalità.FlagPunteggio = False", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#1/6/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Riserva", dbBoolean, , , 0)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.Riserva = False", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#1/16/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "Percentualepunteggi", dbInteger, , , 100)
        db.Execute "UPDATE Località SET Località.Percentualepunteggi = 100", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#2/8/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "PunteggioFasce", dbBoolean, , , 0)
        db.Execute "UPDATE Località SET Località.PunteggioFasce = 0", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#4/10/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "PercentualepunteggiStaff", dbInteger, , , 100)
        db.Execute "UPDATE Località SET Località.PercentualepunteggiStaff = 100", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#4/29/2018#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "PrgPerAnno", dbBoolean, , , 0)
        db.Execute "UPDATE gareLocalità SET gareLocalità.PrgPerAnno = False", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#5/18/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "OffsetRicevute", dbLong, , , 0)
        db.Execute "UPDATE Località SET Località.OffsetRicevute = 1", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#9/1/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "CodFiscale", dbText, 16)
    End If
    If CLng(DataVersione) < CLng(#11/3/2018#) Then
        If StrComp(Comitato, "FIN", vbTextCompare) = 0 Then
            db.Execute "UPDATE Regioni SET Regioni.Codice = ""XXX"", Regioni.Regione = ""Non definita"", Regioni.Sigla = ""XXX"", Regioni.Nazionale = 1 WHERE Regioni.Codice=""---""", DbFailOnError
            risposta = ModificaCampo_valoreiniziale(db, "Società", "CodRegSocietà", "XXX")
        End If
        risposta = AggiungiCampoStorico(db, "Distanze", "CodiceFin", dbText, 2)
        ApplicaCodiciDistanze db, front
        risposta = creaTabella(db, "AtletiSoloStaffetta", "IdLocalità")
        risposta = AggiungiCampoStorico(db, "AtletiSoloStaffetta", "CodiceAtleta", dbText, 15)
        CreaIndiceStorico db, "AtletiSoloStaffetta", "IdLocalitàCodiceAtleta", "IdLocalità", "CodiceAtleta", , , , True, True
        risposta = CreaRelazioneStorica(db, "Località", "AtletiSoloStaffetta", ("Idlocalità:IdLocalità"))
        risposta = AggiungiCampoStorico(db, "Località", "NumPiazzamentiValidi", dbInteger, , , 0) 'num. piazzamenti validi per societa
        risposta = AggiungiCampoStorico(db, "Passaggi", "Squalifica", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "Esportabile", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "SqualificaDalNumPassaggio", dbInteger, , , 1)
        db.Execute "UPDATE Staffette SET Staffette.Esportabile = True", DbFailOnError
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.SqualificaDalNumPassaggio = 1", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#11/4/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "CodiceSqualifica", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "CodiceSqualifica", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta1", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta2", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta3", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta4", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscritti", "OnLine", dbBoolean, , , 0)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.CodiceSqualifica = 0;", DbFailOnError
        db.Execute "UPDATE Staffette SET Staffette.CodiceSqualifica = 0;", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#11/5/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "OraGara", dbText, 4, , "0000")
    End If
    If CLng(DataVersione) < CLng(#12/5/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "GaraModificata", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "TipoCrono", dbText, 1)
        risposta = AggiungiCampoStorico(db, "Staffette", "ProgressivoSocietà", dbInteger, , , 1)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "TrasferimentoFin", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "DescRido", dbText, 255)
    End If
    If CLng(DataVersione) < CLng(#1/12/2019#) Then
        Dim PercorsoBaseWeb As String
        risposta = AggiungiCampoStorico(db, "Meetingiscrizioni", "SessoGaraPFin", dbText, 1)
        risposta = AggiungiCampoStorico(db, "Località", "RisultatiWeb", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscritti", "OnLine", dbBoolean, , , 0)
        PercorsoBaseWeb = PercorsoDatabase & "appoggiofile\web\"
        If Dir(PercorsoBaseWeb, vbDirectory) = "" Then
            MkDir (PercorsoBaseWeb)
        End If
    End If
    If CLng(DataVersione) < CLng(#2/2/2019#) Then
        risposta = AggiungiCampoStorico(db, "Località", "ClSocietaWeb", dbBoolean, , , 0)
        risposta = creaTabella(db, "LinkWebAggiuntivi", "IdLocalità")
        risposta = AggiungiCampoStorico(db, "LinkWebAggiuntivi", "LinkDesc", dbText, 50)
        risposta = AggiungiCampoStorico(db, "LinkWebAggiuntivi", "LinkPath", dbText, 150)
        risposta = CreaRelazioneStorica(db, "Località", "LinkWebAggiuntivi", ("Idlocalità:IdLocalità"))
        risposta = AggiungiCampoStorico(db, "Società", "CodFiscale", dbText, 30)
    End If
    If CLng(DataVersione) < CLng(#4/24/2019#) Then
        risposta = ModificaCampo_valoreiniziale(db, "MeetingIscrizioni", "Corsia", 98)
        risposta = ModificaCampo_valoreiniziale(db, "Staffette", "Corsia", 98)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.Corsia = 98 WHERE MeetingIscrizioni.Corsia=99;", DbFailOnError
        db.Execute "UPDATE Staffette SET Staffette.Corsia = 98 WHERE Staffette.Corsia=99;", DbFailOnError
    End If
    If CLng(DataVersione) < CLng(#4/29/2019#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "ProgressivoSocietà", dbInteger, , , 1)
    End If
    If CLng(DataVersione) < CLng(#6/1/2019#) Then
        risposta = modificaCampo(db, "TempiRecordAtleti", "Atleta", "Text", 120)
    End If
    If CLng(DataVersione) < CLng(#1/10/2020#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "NumeroCartellino", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/12/2021#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Serie", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Batteria", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PosizioneTempoIscrizione", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#5/31/2021#) Then
        risposta = AggiungiCampoStorico(db, "LocalitàTurni", "Note", dbMemo)
    End If
    If CLng(DataVersione) < CLng(#5/31/2021#) Then
        risposta = modificaCampo(db, "Società", "Società", "Text", 70)
        risposta = modificaCampo(db, "Società", "Società", "Text", 70)
    End If
    If CLng(DataVersione) < CLng(#6/16/2021#) Then
        risposta = AggiungiCampoStorico(db, "Località", "StaffettaVirtuale", dbBoolean, , , 0)
        risposta = creaTabella(db, "ClSocietaAggiuntiva")
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "IdLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "TipoClassifica", dbText, 1)
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "CodSocietà", dbText, 15)
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "Oro", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "Argento", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "Bronzo", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "Punti", dbSingle, , , 0)
        CreaIndiceStorico db, "ClSocietaAggiuntiva", "PrimaryKey", "IdLocalità", "CodSocietà", , , , True, True
        CreaIndiceStorico db, "ClSocietaAggiuntiva", "IdLocalità", "IdLocalità"
        risposta = CreaRelazioneStorica(db, "Località", "ClSocietaAggiuntiva", "IdLocalità:IdLocalità")
    End If
    If CLng(DataVersione) < CLng(#10/30/2021#) Then
        risposta = creaTabella(db, "GruppiCategoriaLocalità")
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "IdLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "GruppoCategoria", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "LimiteMin", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "LimiteMax", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "DescGruppo", dbText, 12)
        CreaIndiceStorico db, "GruppiCategoriaLocalità", "PrimaryKey", "IdLocalità", "GruppoCategoria", , , , True, True
        CreaIndiceStorico db, "GruppiCategoriaLocalità", "IdLocalità", "IdLocalità"
        risposta = CreaRelazioneStorica(db, "Località", "GruppiCategoriaLocalità", "IdLocalità:IdLocalità")
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "GruppoCategoria", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PiazzGruppoCat", dbInteger, , 0)
    End If
    If CLng(DataVersione) < CLng(#10/31/2021#) Then
        risposta = AggiungiCampoStorico(db, "LinkWebAggiuntivi", "Percorso", dbText, 150)
        risposta = modificaCampo(db, "LinkWebAggiuntivi", "LinkDesc", "Text", 150)
    End If
    If CLng(DataVersione) < CLng(#12/4/2021#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "OrdinePartenza", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#12/27/2021#) Then
        ApplicaCodiciDistanze db, front
    End If
    If CLng(DataVersione) < CLng(#1/26/2022#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "intervalloGara", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "inizioGara", dbDate)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Cronologico", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Pausa", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#5/10/2022#) Then
        risposta = EliminaRelazione(db, "Società", "Staffette")
        risposta = EliminaRelazione(db, "Società", "MeetingAtleti")
        risposta = EliminaRelazione(db, "MeetingAtleti", "MeetingIscritti")
        risposta = EliminaRelazione(db, "MeetingAtleti", "Staffette")
        risposta = EliminaRelazione(db, "MeetingAtleti", "Staffette")
        risposta = EliminaRelazione(db, "MeetingAtleti", "Staffette")
        risposta = EliminaRelazione(db, "MeetingAtleti", "Staffette")
        risposta = EliminaRelazione(db, "MeetingAtleti", "Combinata")
        risposta = EliminaRelazione(db, "MeetingAtleti", "AtletiSoloStaffetta")
        risposta = EliminaRelazione(db, "MeetingIscritti", "Combinata")
        risposta = EliminaRelazione(db, "MeetingIscritti", "MeetingIscrizioni")
        risposta = modificaCampo(db, "Società", "CodSocietà", "string", 16)
        risposta = modificaCampo(db, "MeetingAtleti", "CodSocietà", "string", 16)
        risposta = modificaCampo(db, "MeetingAtleti", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "MeetingIscritti", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "MeetingIscrizioni", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta1", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta2", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta3", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta4", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodSocietà", "string", 16)
        risposta = modificaCampo(db, "Combinata", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "AtletiSoloStaffetta", "CodiceAtleta", "string", 16)
        risposta = CreaRelazioneStorica(db, "Società", "Staffette", ("CodSocietà:CodSocietà"))
        risposta = CreaRelazioneStorica(db, "Società", "MeetingAtleti", ("CodSocietà:CodSocietà"))
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "MeetingIscritti", ("CodiceAtleta:CodiceAtleta"))
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "Staffette", ("CodiceAtleta:CodiceAtleta1"))
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "Staffette", ("CodiceAtleta:CodiceAtleta2:1"))
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "Staffette", ("CodiceAtleta:CodiceAtleta3:2"))
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "Staffette", ("CodiceAtleta:CodiceAtleta4:3"))
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "Combinata", ("CodiceAtleta:CodiceAtleta"))
        risposta = CreaRelazioneStorica(db, "MeetingAtleti", "AtletiSoloStaffetta", ("CodiceAtleta:CodiceAtleta"))
        risposta = CreaRelazioneStorica(db, "MeetingIscritti", "Combinata", ("CodiceAtleta:CodiceAtleta"), ("IdLocalità:IdLocalità"))
        risposta = CreaRelazioneStorica(db, "MeetingIscritti", "MeetingIscrizioni", ("CodiceAtleta:CodiceAtleta"), ("IdLocalità:IdLocalità"))
        risposta = ModificaCampo_valoreiniziale(db, "MeetingIscrizioni", "OnLine", -1)
        risposta = ModificaCampo_valoreiniziale(db, "MeetingIscritti", "OnLine", -1)
    End If
    If CLng(DataVersione) < CLng(#5/22/2022#) Then
        risposta = AggiungiCampoStorico(db, "ClassificaSocietà", "TipoAtleti", dbText, 1)
        risposta = AggiungiCampoStorico(db, "ClSocietaAggiuntiva", "TipoAtleti", dbText, 1)
    End If
    If CLng(DataVersione) < CLng(#5/28/2022#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "Batteria", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#6/1/2022#) Then
        risposta = eliminaIndice(db, "ClSocietaAggiuntiva", "PrimaryKey")
        CreaIndiceStorico db, "ClSocietaAggiuntiva", "PrimaryKey", "IdLocalità", "TipoClassifica", "CodSocietà", , , True, True
        risposta = CreaRelazioneStorica(db, "Località", "ClSocietaAggiuntiva", ("IdLocalità:IdLocalità"))
    End If
    If CLng(DataVersione) < CLng(#11/30/2022#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PuntiJolly", dbBoolean, , , 0)
        If risposta Then
            db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.PuntiJolly = 0", DbFailOnError
        End If
        risposta = AggiungiCampoStorico(db, "Staffette", "PuntiJolly", dbBoolean, , , 0)
        If risposta Then
            db.Execute "UPDATE staffette SET Staffette.PuntiJolly = 0", DbFailOnError
        End If
        risposta = AggiungiCampoStorico(db, "Località", "CoefficienteJolly", dbSingle, , , 1)
        If risposta Then
            db.Execute "UPDATE Località SET Località.CoefficienteJolly = 1", DbFailOnError
        End If
    End If
    If CLng(DataVersione) < CLng(#1/2/2023#) Then
        AccodaRegioniStoriche db, front
    End If
    If CLng(DataVersione) < CLng(#1/4/2023#) Then
        risposta = AggiungiCampoStorico(db, "Località", "SqualificaCombinata", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "PenalitaSqualifica", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "TipoCampionato", "DescCampionatoAgonisti", dbText, 60)
    End If
    If CLng(DataVersione) < CLng(#3/12/2023#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "TipoCronometraggio", dbText, 1)
        risposta = AggiungiCampoStorico(db, "Staffette", "PiazzAss", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "NumStaffetteDuplicateValide", dbInteger, , , 1)
    End If
    If CLng(DataVersione) < CLng(#10/22/2023#) Then
        risposta = AggiungiCampoStorico(db, "Località", "TipoNumStaffetteDuplicateValide", dbInteger, , , 1)
    End If
    If CLng(DataVersione) < CLng(#11/16/2023#) Then
        risposta = AggiungiCampoStorico(db, "Località", "StaffettePuntiTabDoppi", dbBoolean, , , 0)
        risposta = ModificaCampo_valoreiniziale(db, "Località", "MaxGareAtleta", 3)
    End If
    If CLng(DataVersione) < CLng(#2/8/2025#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "DueAtletiCorsia", dbBoolean, , , 0)
        risposta = creaTabella(db, "AssegnazioneCorsieDueAtleti")
        risposta = AggiungiCampoStorico(db, "AssegnazioneCorsieDueAtleti", "NumPartenti", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "AssegnazioneCorsieDueAtleti", "NumCorsie", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "AssegnazioneCorsieDueAtleti", "Ordine", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "AssegnazioneCorsieDueAtleti", "Corsia", dbInteger, , , 0)
        CreaIndiceStorico db, "AssegnazioneCorsieDueAtleti", "PrimaryKey", "NumPartenti", "NumCorsie", "Ordine", , , True, True
        AccodaCorsieStoriche db, front
    End If
    If CLng(DataVersione) < CLng(#5/2/2026#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "flagTempoRettificato", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "flagTempoMedia", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "TempoOrigine", dbSingle, , , 0)
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.flagTempoRettificato = 0", DbFailOnError
        db.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.TempoOrigine = 0", DbFailOnError
    End If
End Sub

Private Sub AggiornaStoricoModello(ByVal db As Object, ByVal DataVersione As Date)
    Dim risposta As Boolean
    If DataVersione < #5/3/2010# Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "IdGaraLocalitàOld", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "IdLocalitàOld", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "CodiceAtletaOld", dbText, 10)
    End If
    If DataVersione < #5/5/2010# Then
        risposta = AggiungiCampoStorico(db, "Località", "AnnoFuoriGara", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "AnnoFuoriGaraOld", dbInteger, , , 0)
    End If
    If DataVersione < #6/8/2010# Then
        risposta = creaTabella(db, "TempiRecord", "Idrecord", True)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "IdLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Cat", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Gara", dbText, 15)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Sesso", dbText, 1)
        risposta = AggiungiCampoStorico(db, "TempiRecord", "TempoRecord", dbSingle, , , 0)
        risposta = creaTabella(db, "TempiRecordAtleti", "IdLocalità", True)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "IdRecord", dbLong, , , 0)
        CreaIndiceStorico db, "TempiRecordAtleti", "IdRecord", "IdRecord"
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Atleta", dbText, 50)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Societa", dbText, 50)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "AnnoRif", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "IdRecord", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "GestioneRecord", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "IdRecord", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#11/15/2010#) Then
        risposta = AggiungiCampoStorico(db, "Località", "ClassificaVeterani", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "BatteriaInRisultati", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/20/2011#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Assente", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/27/2011#) Then
        risposta = eliminaCampo(db, "MeetingIscrizioni", "Arrotonda")
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Arrotonda", dbBoolean, , , -1)
    End If
    If CLng(DataVersione) < CLng(#2/10/2011#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "AssegnaCorsia", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "CodiceRegione", dbText, 3)
        risposta = AggiungiCampoStorico(db, "Società", "CodProgrSocietà", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "Società", "CodRegSocietà", dbText, 3, , "TOS")
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "SerieCrono", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "ProgressivoCronologico", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/2/2011#) Then
        risposta = eliminaCampo(db, "MeetingIscrizioni", "Batteria")
        risposta = eliminaCampo(db, "GareLocalità", "CategoriaI")
        risposta = eliminaCampo(db, "GareLocalità", "CategoriaF")
    End If
    If CLng(DataVersione) < CLng(#5/1/2011#) Then
        RinominaCampoStorico db, "MeetingIscrizioni", "Assente", "GaraAssente"
    End If
    If CLng(DataVersione) < CLng(#2/3/2012#) Then
        risposta = eliminaCampo(db, "Località", "Sigla")
        risposta = AggiungiCampoStorico(db, "Località", "LimiteGareClMSocieta", dbInteger, , , 10000)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteGareClFSocieta", dbInteger, , , 10000)
        risposta = AggiungiCampoStorico(db, "Località", "EscludiOrgSocieta", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "ClassificaSocietà", "NumGare", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#5/15/2012#) Then
        risposta = modificaCampo(db, "TipoCampionato", "DescCampionato", "Text", 50)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "RecordMO", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "RecordEU", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "RecordIT", dbSingle, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "NumPassaggi", dbInteger, , , 1)
        risposta = AggiungiCampoStorico(db, "Passaggi", "Parziale", dbText, 10)
    End If
    If CLng(DataVersione) < CLng(#5/20/2012#) Then
        risposta = eliminaCampo(db, "MeetingIscritti", "RecordCartellino")
        risposta = eliminaCampo(db, "MeetingIscritti", "IdAtleta")
        risposta = eliminaCampo(db, "MeetingIscritti", "VincoloTurno")
        risposta = eliminaCampo(db, "MeetingIscritti", "IdIscritti")
    End If
    If CLng(DataVersione) < CLng(#1/21/2013#) Then
        risposta = AggiungiCampoStorico(db, "Località", "coefficientePunti", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/1/2013#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscritti", "RecordCartellino", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/20/2013#) Then
        risposta = AggiungiCampoStorico(db, "Località", "LimitePerformance", dbInteger, , , 20)
        risposta = AggiungiCampoStorico(db, "Località", "FlagClassificaRegione", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PiazzamentoRegione", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#12/22/2013#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "OrdineTempoIscrizione", dbInteger, , , 0)
        risposta = eliminaCampo(db, "Società", "Responsabile")
        risposta = eliminaCampo(db, "Società", "Presso")
        risposta = eliminaCampo(db, "Società", "RecapitoResp")
        risposta = eliminaCampo(db, "Società", "TelefonoResp")
        risposta = eliminaCampo(db, "Società", "FaxResp")
        risposta = eliminaCampo(db, "Società", "EmailResp")
        risposta = AggiungiCampoStorico(db, "Società", "CodSocietàOld", dbText, 10)
        risposta = AggiungiCampoStorico(db, "Società", "DescRicevuta", dbText, 50)
        risposta = AggiungiCampoStorico(db, "Ricevute", "DescRicevuta", dbText, 50)
        risposta = AggiungiCampoStorico(db, "Ricevute", "Progressivo", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#12/23/2013#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "Corsia", dbInteger, , , 99)
        risposta = AggiungiCampoStorico(db, "Staffette", "Serie", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SerieCrono", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#10/28/2014#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "RecordValido", dbInteger, , , -1)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Localita", dbText, 50)
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "DataRif", dbDate)
    End If
    If CLng(DataVersione) < CLng(#2/8/2015#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "OnLine", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#2/19/2015#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "AssegnaCorsia", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "GaraAssente", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#2/23/2015#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "TipoCrono", dbText, 1, , "A")
    End If
    If CLng(DataVersione) < CLng(#2/28/2015#) Then
        risposta = AggiungiCampoStorico(db, "Località", "LimiteSingolaGara", dbBoolean, , , 0)
        risposta = ModificaCampo_valoreiniziale(db, "Località", "LimiteGareClMSocieta", 1000)
        risposta = ModificaCampo_valoreiniziale(db, "Località", "LimiteGareClFSocieta", 1000)
    End If
    If CLng(DataVersione) < CLng(#6/8/2015#) Then
        risposta = AggiungiCampoStorico(db, "TempiRecord", "Atleti", dbText, 100)
    End If
    If CLng(DataVersione) < CLng(#10/30/2015#) Then
        risposta = AggiungiCampoStorico(db, "Passaggi", "Registrazione", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#11/22/2015#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Corsie", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/31/2016#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "ClassificaPerAnno", dbBoolean, , , -1)
    End If
    If CLng(DataVersione) < CLng(#3/10/2016#) Then
        risposta = AggiungiCampoStorico(db, "Località", "PuntiCombinataComePunti", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteGaraCat", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/22/2016#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "IdGaraDest", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Livello", dbText, 1, , "D")
    End If
    If CLng(DataVersione) < CLng(#4/30/2016#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PuntiValidiClSocietà", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PuntiValidiClSocietàPerformance", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "Località", "MaxGareAtleta", dbInteger, , , 10)
    End If
    If CLng(DataVersione) < CLng(#6/6/2016#) Then
        risposta = AggiungiCampoStorico(db, "TempiRecordAtleti", "Vasca", dbInteger, , , 50)
        risposta = modificaCampo(db, "TempiRecord", "IdLocalità", "Long")
    End If
    If CLng(DataVersione) < CLng(#10/2/2016#) Then
        risposta = AggiungiCampoStorico(db, "Passaggi", "NumPassaggio", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Passaggi", "UltimoPassaggio", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Passaggi", "PassaggioPost", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteStaffetteClMSocieta", dbInteger, , , 1000)
        risposta = AggiungiCampoStorico(db, "Località", "LimiteStaffetteClFSocieta", dbInteger, , , 1000)
    End If
    If CLng(DataVersione) < CLng(#11/3/2017#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "giovanissimi", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/6/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Riserva", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/16/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "Percentualepunteggi", dbInteger, , , 100)
    End If
    If CLng(DataVersione) < CLng(#2/8/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "PunteggioFasce", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#4/10/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "PercentualepunteggiStaff", dbInteger, , , 100)
    End If
    If CLng(DataVersione) < CLng(#4/29/2018#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "PrgPerAnno", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#5/18/2018#) Then
        risposta = AggiungiCampoStorico(db, "Località", "OffsetRicevute", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#9/1/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "CodFiscale", dbText, 16)
    End If
    If CLng(DataVersione) < CLng(#11/3/2018#) Then
        risposta = creaTabella(db, "AtletiSoloStaffetta", "IdLocalità")
        risposta = AggiungiCampoStorico(db, "AtletiSoloStaffetta", "CodiceAtleta", dbText, 15)
        CreaIndiceStorico db, "AtletiSoloStaffetta", "IdLocalitàCodiceAtleta", "IdLocalità", "CodiceAtleta", , , , True, True
        risposta = CreaRelazioneStorica(db, "Località", "AtletiSoloStaffetta", ("Idlocalità:IdLocalità"))
        risposta = AggiungiCampoStorico(db, "Località", "NumPiazzamentiValidi", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Passaggi", "Squalifica", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "Esportabile", dbBoolean, , , -1)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "SqualificaDalNumPassaggio", dbInteger, , , 1)
    End If
    If CLng(DataVersione) < CLng(#11/4/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "CodiceSqualifica", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "CodiceSqualifica", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta1", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta2", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta3", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "SqualificaAtleta4", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscritti", "OnLine", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#11/5/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "OraGara", dbText, 4, , "0000")
    End If
    If CLng(DataVersione) < CLng(#12/5/2018#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "GaraModificata", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "TipoCrono", dbText, 1)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "TrasferimentoFin", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "DescRido", dbText, 255)
    End If
    If CLng(DataVersione) < CLng(#1/12/2019#) Then
        risposta = AggiungiCampoStorico(db, "Meetingiscrizioni", "SessoGaraPFin", dbText, 1)
        risposta = AggiungiCampoStorico(db, "Località", "RisultatiWeb", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscritti", "OnLine", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#2/2/2019#) Then
        risposta = AggiungiCampoStorico(db, "Località", "ClSocietaWeb", dbBoolean, , , 0)
        risposta = creaTabella(db, "LinkWebAggiuntivi", "IdLocalità")
        risposta = AggiungiCampoStorico(db, "LinkWebAggiuntivi", "LinkDesc", dbText, 50)
        risposta = AggiungiCampoStorico(db, "LinkWebAggiuntivi", "LinkPath", dbText, 150)
        risposta = AggiungiCampoStorico(db, "Società", "CodFiscale", dbText, 30)
    End If
    If CLng(DataVersione) < CLng(#4/24/2019#) Then
        risposta = ModificaCampo_valoreiniziale(db, "MeetingIscrizioni", "Corsia", 98)
        risposta = ModificaCampo_valoreiniziale(db, "staffette", "Corsia", 98)
    End If
    If CLng(DataVersione) < CLng(#4/29/2019#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "ProgressivoSocietà", dbInteger, , , 1)
    End If
    If CLng(DataVersione) < CLng(#6/1/2019#) Then
        risposta = modificaCampo(db, "TempiRecordAtleti", "Atleta", "Text", 120)
    End If
    If CLng(DataVersione) < CLng(#1/10/2020#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "NumeroCartellino", dbLong, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/12/2021#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Serie", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "Batteria", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PosizioneTempoIscrizione", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#5/31/2021#) Then
        risposta = AggiungiCampoStorico(db, "LocalitàTurni", "Note", dbMemo)
    End If
    If CLng(DataVersione) < CLng(#6/16/2021#) Then
        risposta = AggiungiCampoStorico(db, "Località", "StaffettaVirtuale", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#10/30/2021#) Then
        risposta = creaTabella(db, "GruppiCategoriaLocalità")
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "IdLocalità", dbLong, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "GruppoCategoria", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "LimiteMin", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "LimiteMax", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GruppiCategoriaLocalità", "DescGruppo", dbText, 12)
        CreaIndiceStorico db, "GruppiCategoriaLocalità", "PrimaryKey", "IdLocalità", "GruppoCategoria", , , , True, True
        CreaIndiceStorico db, "GruppiCategoriaLocalità", "IdLocalità", "IdLocalità"
        risposta = CreaRelazioneStorica(db, "Località", "GruppiCategoriaLocalità", "IdLocalità:IdLocalità")
        risposta = AggiungiCampoStorico(db, "MeetingAtleti", "GruppoCategoria", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PiazzGruppoCat", dbInteger, , 0)
    End If
    If CLng(DataVersione) < CLng(#10/31/2021#) Then
        risposta = AggiungiCampoStorico(db, "LinkWebAggiuntivi", "Percorso", dbText, 150)
        risposta = modificaCampo(db, "LinkWebAggiuntivi", "LinkDesc", "Text", 150)
    End If
    If CLng(DataVersione) < CLng(#12/4/2021#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "OrdinePartenza", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#1/26/2022#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "intervalloGara", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "inizioGara", dbDate)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Cronologico", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "GareLocalità", "Pausa", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#5/10/2022#) Then
        risposta = modificaCampo(db, "Società", "CodSocietà", "string", 16)
        risposta = modificaCampo(db, "MeetingAtleti", "CodSocietà", "string", 16)
        risposta = modificaCampo(db, "MeetingAtleti", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "MeetingIscritti", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "MeetingIscrizioni", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta1", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta2", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta3", "string", 16)
        risposta = modificaCampo(db, "Staffette", "CodiceAtleta4", "string", 16)
        risposta = modificaCampo(db, "Combinata", "CodiceAtleta", "string", 16)
        risposta = modificaCampo(db, "AtletiSoloStaffetta", "CodiceAtleta", "string", 16)
        risposta = ModificaCampo_valoreiniziale(db, "MeetingIscrizioni", "OnLine", -1)
        risposta = ModificaCampo_valoreiniziale(db, "MeetingIscritti", "OnLine", -1)
    End If
    If CLng(DataVersione) < CLng(#5/22/2022#) Then
        risposta = AggiungiCampoStorico(db, "ClassificaSocietà", "TipoAtleti", dbText, 1)
    End If
    If CLng(DataVersione) < CLng(#5/28/2022#) Then
        risposta = AggiungiCampoStorico(db, "Staffette", "Batteria", dbInteger, , , 0)
    End If
    If CLng(DataVersione) < CLng(#11/30/2022#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "PuntiJolly", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Staffette", "PuntiJolly", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "CoefficienteJolly", dbSingle, , , 1)
    End If
    If CLng(DataVersione) < CLng(#1/4/2023#) Then
        risposta = AggiungiCampoStorico(db, "Località", "SqualificaCombinata", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "PenalitaSqualifica", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "TipoCampionato", "DescCampionatoAgonisti", dbText, 60)
    End If
    If CLng(DataVersione) < CLng(#3/12/2023#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "TipoCronometraggio", dbText, 1)
        risposta = AggiungiCampoStorico(db, "Staffette", "PiazzAss", dbInteger, , , 0)
        risposta = AggiungiCampoStorico(db, "Località", "NumStaffetteDuplicateValide", dbInteger, , , 1)
    End If
    If CLng(DataVersione) < CLng(#10/22/2023#) Then
        risposta = AggiungiCampoStorico(db, "Località", "TipoNumStaffetteDuplicateValide", dbInteger, , , 1)
    End If
    If CLng(DataVersione) < CLng(#11/16/2023#) Then
        risposta = AggiungiCampoStorico(db, "Località", "StaffettePuntiTabDoppi", dbBoolean, , , 0)
        risposta = ModificaCampo_valoreiniziale(db, "Località", "MaxGareAtleta", 3)
    End If
    If CLng(DataVersione) < CLng(#2/8/2025#) Then
        risposta = AggiungiCampoStorico(db, "GareLocalità", "DueAtletiCorsia", dbBoolean, , , 0)
    End If
    If CLng(DataVersione) < CLng(#5/2/2026#) Then
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "flagTempoRettificato", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "flagTempoMedia", dbBoolean, , , 0)
        risposta = AggiungiCampoStorico(db, "MeetingIscrizioni", "TempoOrigine", dbSingle, , , 0)
    End If
End Sub
Public Function RandomNumbers(Upper As Integer, _
Optional Lower As Integer = 1, _
Optional HowMany As Integer = 1, _
Optional Unique As Boolean = True) As Variant

On Error GoTo LocalError
If HowMany > ((Upper + 1) - (Lower - 1)) Then Exit Function
Dim x As Integer
Dim n As Integer
Dim arrNums() As Variant
Dim colNumbers As New Collection

ReDim arrNums(HowMany - 1)
With colNumbers
'First populate the collection
For x = Lower To Upper
.Add x
Next x
For x = 0 To HowMany - 1
n = RandomNumber(0, colNumbers.Count + 1)
arrNums(x) = colNumbers(n)
If Unique Then
colNumbers.Remove n
End If
Next x
End With
Set colNumbers = Nothing
RandomNumbers = arrNums
Exit Function
LocalError:
'Justin (just in case)
RandomNumbers = ""
End Function
Public Function RandomNumber(Upper As Integer, _
    Lower As Integer) As Integer
    'Generates a Random Number BETWEEN the LOWER and UPPER values
    Randomize
    RandomNumber = Int((Upper - Lower + 1) * Rnd + Lower)
End Function
Function EsportaExcel(nomeQuery As String, Optional Filexls As String = "") As String
On Error GoTo err_EsportaExcel
    Dim NomeFile As String
    Dim TestoMessaggio As String
    Dim risposta As Integer
    If Filexls = "" Then
        NomeFile = EsportaModelloExcel("Estratti")
    Else
        NomeFile = EsportaModelloExcel(Filexls)
    End If
    If NomeFile <> "" Then
        DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel7, nomeQuery, NomeFile
    End If
    EsportaExcel = NomeFile
exit_EsportaExcel:
    Exit Function
err_EsportaExcel:
    EsportaExcel = ""
    Resume exit_EsportaExcel
End Function
Function EsportaModelloExcel(NomeModello As String) As String
On Error GoTo Error_CreaNomeFile
    Dim NomeFile As String
    Dim PercorsoSalvataggio
    Dim fs As Object

    Set fs = CreateObject("scripting.filesystemobject")
    PercorsoSalvataggio = PercorsoDatabase & "AppoggioFile\"
    If Not fs.FolderExists(PercorsoSalvataggio) Then
        fs.CreateFolder (PercorsoSalvataggio)
    End If
    NomeFile = NomeModello & ".xls"
    NomeFile = PercorsoSalvataggio & NomeFile
    NomeModello = PercorsoDatabase & "Modelli\" & NomeModello & ".xls"
    fs.CopyFile NomeModello, NomeFile
    EsportaModelloExcel = NomeFile
Exit_CreaNomeFile:
    Set fs = Nothing
    Exit Function
Error_CreaNomeFile:
    EsportaModelloExcel = ""
    Resume Exit_CreaNomeFile
End Function
Function RoundCC(x)
    Const Factor = 10
    RoundCC = Int(x * Factor + 0.5) / Factor
End Function
Public Function ConcatRelated(strField1 As String, strField2 As String, _
    strField3 As String, strTable As String, _
    Optional strWhere As String, _
    Optional strOrderBy As String, _
    Optional strSeparator = ", ") As Variant
On Error GoTo Err_Handler
    'Purpose:   Generate a concatenated string of related records.
    'Return:    String variant, or Null if no matches.
    'Arguments: strField1 = name of field to get results from and concatenate.
    '           strField2 = name of field to get results from and concatenate.
    '           strTable = name of a table or query.
    '           strWhere = WHERE clause to choose the right values.
    '           strOrderBy = ORDER BY clause, for sorting the values.
    '           strSeparator = characters to use between the concatenated values.
    'Notes:     1. Use square brackets around field/table names with spaces or odd characters.
    '           2. strField can be a Multi-valued field (A2007 and later), but strOrderBy cannot.
    '           3. Nulls are omitted, zero-length strings (ZLSs) are returned as ZLSs.
    '           4. Returning more than 255 characters to a recordset triggers this Access bug:
    '               http://allenbrowne.com/bug-16.html
    Dim rs As Object         'Related records
    Dim rsMV As Object       'Multi-valued field recordset
    Dim strSql As String            'SQL statement
    Dim strOut As String            'Output string to concatenate to.
    Dim lngLen As Long              'Length of string.
    Dim bIsMultiValue As Boolean    'Flag if strField is a multi-valued field.

    'Initialize to Null
    ConcatRelated = Null

    'Build SQL string, and get the records.
    If strField3 <> vbNullString Then
        strSql = "SELECT " & strField1 & "," & strField2 & "," & strField3 & " FROM " & strTable
    ElseIf strField2 <> vbNullString Then
        strSql = "SELECT " & strField1 & "," & strField2 & " FROM " & strTable
    Else
        strSql = "SELECT " & strField1 & " FROM " & strTable
    End If
    If strWhere <> vbNullString Then
        strSql = strSql & " WHERE " & strWhere
    End If
    If strOrderBy <> vbNullString Then
        strSql = strSql & " ORDER BY " & strOrderBy
    End If
    Set rs = CurrentDb.OpenRecordset(strSql, dbOpenDynaset)
    'Determine if the requested field is multi-valued (Type is above 100.)
    bIsMultiValue = (rs(0).Type > 100)

    'Loop through the matching records
    Do While Not rs.EOF
        If bIsMultiValue Then
            'For multi-valued field, loop through the values
            Set rsMV = rs(0).Value
            Do While Not rsMV.EOF
                If Not IsNull(rsMV(0)) Then
                    strOut = strOut & rsMV(0) & strSeparator
                End If
                rsMV.MoveNext
            Loop
            Set rsMV = Nothing
        ElseIf Not IsNull(rs(0)) Then
            If strField3 <> vbNullString Then
                strOut = strOut & rs(0) & "-" & rs(1) & "-" & rs(2) & strSeparator
            ElseIf strField2 <> vbNullString Then
                strOut = strOut & rs(0) & "-" & rs(1) & strSeparator
            Else
                strOut = strOut & rs(0) & strSeparator
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close

    'Return the string without the trailing separator.
    lngLen = Len(strOut) - Len(strSeparator)
    If lngLen > 0 Then
        ConcatRelated = Left(strOut, lngLen)
    End If

Exit_Handler:
    'Clean up
    Set rsMV = Nothing
    Set rs = Nothing
    Exit Function

Err_Handler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, "ConcatRelated()"
    Resume Exit_Handler
End Function
Function modVBA(a, b)
    modVBA = a - (b * Fix(a \ b))
End Function
Function NomefileLocalita()
    Dim NomeFile As String

    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomefileLocalita = LCase(NomeFile)
End Function
Function DeleteImportErrors()
    Dim n As Integer
    Dim db As Object

    Set db = CurrentDb
    For n = db.TableDefs.Count - 1 To 0 Step -1
    ' loop through all tables
        If InStr(1, db.TableDefs(n).Name, "ErroriImportazione") > 0 Then
        ' if table is import errors table
            DoCmd.DeleteObject acTable, db.TableDefs(n).Name
            ' delete table
        End If
    Next n
End Function
Function ExportCurrentReportToExcel()
On Error GoTo Problem
    Dim errDesc, errNo
    DoCmd.OutputTo acOutputReport, Screen.ActiveReport.Name, acFormatXLS, Screen.ActiveReport.Name & ".xls", True
    Exit Function

Problem:
    errDesc = Err.Description
    errNo = Err.Number
    MsgBox "Error encountered while exporting." & vbCrLf & vbCrLf & "Error No: " & errNo & vbCrLf & vbCrLf & "  Error Desc: " & errDesc, , "There Has Been An ERROR!"
End Function
Sub Ordinamento(nomeQuery As String, NomeCampoProgressivo As String, NomeCampoConfronto As String, Optional verso As Integer = 0, Optional NomeControllo1 As String = "", Optional NomeControllo2 As String = "", Optional NomeControllo3 As String = "", Optional NomeControllo4 As String = "")
On Error GoTo err_Ordinamento
    Dim qdfOrdinamento As Object
    Dim rcsOrdinamento As Object
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Single
    Dim TempControllo1 As Variant
    Dim TempControllo2 As Variant
    Dim TempControllo3 As Variant
    Dim TempControllo4 As Variant
    Dim Controllo1 As Variant
    Dim Controllo2 As Variant
    Dim Controllo3 As Variant
    Dim Controllo4 As Variant

    Set qdfOrdinamento = CurrentDb.QueryDefs(nomeQuery)
    Set rcsOrdinamento = qdfOrdinamento.OpenRecordset()
    If NomeControllo1 <> "" Then
        Controllo1 = rcsOrdinamento(NomeControllo1)
    Else
        Controllo1 = 0
    End If
    If NomeControllo2 <> "" Then
        Controllo2 = rcsOrdinamento(NomeControllo2)
    Else
        Controllo2 = 0
    End If
    If NomeControllo3 <> "" Then
        Controllo3 = rcsOrdinamento(NomeControllo3)
    Else
        Controllo3 = 0
    End If
    If NomeControllo4 <> "" Then
        Controllo4 = rcsOrdinamento(NomeControllo4)
    Else
        Controllo4 = 0
    End If
    Do Until rcsOrdinamento.EOF
        i = 0
        If verso = 0 Then
            Temp = CSng(rcsOrdinamento(NomeCampoConfronto)) + 1
        Else
            Temp = CSng(rcsOrdinamento(NomeCampoConfronto)) - 1
        End If
        If NomeControllo1 <> "" Then
            TempControllo1 = rcsOrdinamento(NomeControllo1)
        Else
            TempControllo1 = 0
        End If
        If NomeControllo2 <> "" Then
            TempControllo2 = rcsOrdinamento(NomeControllo2)
        Else
            TempControllo2 = 0
        End If
        If NomeControllo3 <> "" Then
            TempControllo3 = rcsOrdinamento(NomeControllo3)
        Else
            TempControllo3 = 0
        End If
        If NomeControllo4 <> "" Then
            TempControllo4 = rcsOrdinamento(NomeControllo4)
        Else
            TempControllo4 = 0
        End If
        Do While Controllo1 = TempControllo1 And Controllo2 = TempControllo2 And Controllo3 = TempControllo3 And Controllo4 = TempControllo4
            i = i + 1
            If verso = 0 Then
                If CSng(rcsOrdinamento(NomeCampoConfronto)) < Temp Then 'se ordinamento decrescente
                    x = i
                End If
            Else
                If CSng(rcsOrdinamento(NomeCampoConfronto)) > Temp Then ' se ordinamento crescente
                    x = i
                End If
            End If
            Temp = CSng(rcsOrdinamento(NomeCampoConfronto))
            rcsOrdinamento.Edit
            rcsOrdinamento(NomeCampoProgressivo) = x
            rcsOrdinamento.Update
            rcsOrdinamento.MoveNext
            If rcsOrdinamento.EOF Then
                Exit Do
            End If
            If NomeControllo1 <> "" Then
                Controllo1 = rcsOrdinamento(NomeControllo1)
            Else
                Controllo1 = 0
            End If
            If NomeControllo2 <> "" Then
                Controllo2 = rcsOrdinamento(NomeControllo2)
            Else
                Controllo2 = 0
            End If
            If NomeControllo3 <> "" Then
                Controllo3 = rcsOrdinamento(NomeControllo3)
            Else
                Controllo3 = 0
            End If
            If NomeControllo4 <> "" Then
                Controllo4 = rcsOrdinamento(NomeControllo4)
            Else
                Controllo4 = 0
            End If
        Loop
    Loop
exit_Ordinamento:
    On Error Resume Next
    Set qdfOrdinamento = Nothing
    Set rcsOrdinamento = Nothing
    Exit Sub
err_Ordinamento:
    GestisciErrore "Ordinamento"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_Ordinamento
End Sub
Sub RimuoviOwnerAccess()
    Dim db As Object
    Dim qd As Object
    Dim sSQL As String
    Set db = CurrentDb

    For Each qd In db.QueryDefs
        sSQL = qd.sql
        If InStr(1, sSQL, "WITH OWNERACCESS OPTION", vbTextCompare) > 0 Then
            sSQL = Replace(sSQL, "WITH OWNERACCESS OPTION", "", , , vbTextCompare)
            qd.sql = sSQL
        End If
    Next qd
    MsgBox "Clausola OWNERACCESS rimossa dalle query."
End Sub

Public Function CampoPresenteScambio(ByVal tabella As Object, ByVal Nome As String) As Boolean
    Dim campo As Object
    For Each campo In tabella.Fields
        If StrComp(campo.Name, Nome, vbTextCompare) = 0 Then
            CampoPresenteScambio = True
            Exit Function
        End If
    Next campo
End Function

Public Sub AllineaCampiIscrizione(ByVal db As Object, ByVal modello As Boolean)
    Dim Nome As Variant, t As Object, f As Object
    For Each Nome In Array("MeetingIscrizioni", "Staffette")
        Set t = db.TableDefs(CStr(Nome))
        If Not CampoPresenteScambio(t, "NumeroCartellino") Then
            Set f = t.CreateField("NumeroCartellino", dbText, 50)
            f.AllowZeroLength = False
            t.Fields.Append f
        ElseIf t.Fields("NumeroCartellino").Type <> dbText Then
            db.Execute "ALTER TABLE [" & Nome & "] ALTER COLUMN [NumeroCartellino] TEXT(50)", DbFailOnError
            t.Fields.Refresh
            If Nome = "MeetingIscrizioni" Then
                db.Execute "UPDATE [MeetingIscrizioni] SET [NumeroCartellino]=Null WHERE [NumeroCartellino]='0'", DbFailOnError
            End If
        End If
        Set f = t.Fields("NumeroCartellino")
        f.DefaultValue = vbNullString
        If CampoPresenteScambio(t, "CartellinoLegacy") Then
            db.Execute "UPDATE [" & Nome & "] SET [NumeroCartellino]=CStr(Nz([CartellinoLegacy],0))" & _
                " WHERE [NumeroCartellino] Is Null AND Nz([CartellinoLegacy],0)<>0", DbFailOnError
        End If
        If Not CampoPresenteScambio(t, "AssenzaOnLine") Then
            Set f = t.CreateField("AssenzaOnLine", dbBoolean)
            f.DefaultValue = "No"
            t.Fields.Append f
        Else
            t.Fields("AssenzaOnLine").DefaultValue = "No"
        End If
    Next Nome
    AmpliaTestoScambio db, "MeetingAtleti", "CodiceAtletaOld", 16
    AmpliaTestoScambio db, "Società", "CodSocietàOld", 16
    AmpliaTestoScambio db, "Società", "Società", 70
    If modello Then AmpliaTestoScambio db, "Staffette", "CodSocietà", 16
End Sub

Private Sub AmpliaTestoScambio(ByVal db As Object, ByVal tabella As String, ByVal campo As String, ByVal larghezza As Long)
    If db.TableDefs(tabella).Fields(campo).Size < larghezza Then _
        db.Execute "ALTER TABLE [" & tabella & "] ALTER COLUMN [" & campo & "] TEXT(" & larghezza & ")", DbFailOnError
End Sub

Public Sub AccodaScambioIscrizioni(ByVal db As Object, ByVal destinazione As String, _
    ByVal origine As String, Optional ByVal filtro As String = "")
    Dim sorgente As Object, campo As Object, nomeCampo As String
    Dim colonne As String, valori As String, valore As String, q As Object

    Set sorgente = db.TableDefs(origine)
    For Each campo In db.TableDefs(destinazione).Fields
        nomeCampo = campo.Name
        If CampoPresenteScambio(sorgente, nomeCampo) And nomeCampo <> "Gruppo" And nomeCampo <> "CartellinoLegacy" Then
            valore = "[" & origine & "].[" & nomeCampo & "]"
            If nomeCampo = "NumeroCartellino" Then
                If sorgente.Fields(nomeCampo).Type <> dbText Then
                    valore = "IIf(Nz(" & valore & ",0)=0,Null,CStr(Nz(" & valore & ",0)))"
                End If
            End If
            If Len(colonne) > 0 Then
                colonne = colonne & ","
                valori = valori & ","
            End If
            colonne = colonne & "[" & nomeCampo & "]"
            valori = valori & valore
        End If
    Next campo
    If Len(colonne) = 0 Then Err.Raise vbObjectError + 1854, , "Nessun campo comune per " & destinazione
    Set q = db.CreateQueryDef("", "INSERT INTO [" & destinazione & "] (" & colonne & ")" & _
        " SELECT " & valori & " FROM [" & origine & "]" & filtro)
    q.Execute DbFailOnError
    q.Close
End Sub
