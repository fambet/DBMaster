Attribute VB_Name = "modCostantiApplicativo"
Option Compare Database
Option Explicit

' Nome della CommandBar principale di DBNuoto (barra del menu del programma).
' Usata anche dai moduli comuni della gestione menu (modDBMGestioneMenu,
' modDBMMenuStruttura, modDBMEditorMenu, maschera DBMGestioneMenu).
Public Const NOME_BARRA_MENU As String = "Barra menu DBNuoto"

' Nome del programma, usato dai moduli comuni (titolo "DBMaster -
' Manutenzione", titolo dell'editor del menu). In DBMeeting vale "DBMeeting".
Public Const NOME_APPLICATIVO As String = "DBMaster"

' -----------------------------------------------------------------------------
' DBMMenuRegolaApplicativa (revisione 19/12/2026)
'   Regola del menu propria di DBMaster, chiamata dal modulo comune
'   modDBMGestioneMenu (DBMMenuAggiornaStato) per ogni voce con
'   DaGestire = True, dopo le regole generali della tabella
'   (RichiedeManifestazione, SoloInManutenzione).
'   Restituisce False se la voce NON deve essere disponibile; con
'   NascondiSeNonAbilitata = True la voce viene nascosta.
'   Qui vanno solo i casi che le regole della tabella non coprono.
'   (In DBMeeting la stessa funzione, nel modulo modDBMCostanti, restituisce
'   sempre True.)
'
'   Regole attuali:
'     mnuDBN0099  Importa/EsportaDati > Esporta Dati Fin: non disponibile con
'                 il comitato UISP (prima era una regola scritta nel codice
'                 di modVisibilitaMenuApplicativo, che pero' non la rimetteva
'                 piu' visibile tornando a FIN).
' -----------------------------------------------------------------------------
Public Function DBMMenuRegolaApplicativa(ByVal rs As Object) As Boolean
    Dim tagLetto As String

    DBMMenuRegolaApplicativa = True
    ' Identificativo stabile della voce (lo stesso usato da DBMMenuRisolvi).
    tagLetto = CStr(Nz(rs!TagNuovo, ""))
    If Len(tagLetto) = 0 Then tagLetto = CStr(Nz(rs!TagVoce, ""))
    If Len(tagLetto) = 0 Then tagLetto = CStr(Nz(rs!TagOriginale, ""))

    Select Case UCase$(tagLetto)
        Case "MNUDBN0099"   ' Esporta Dati Fin: solo per FIN
            If ComitatoInizio() = "UISP" Then DBMMenuRegolaApplicativa = False
    End Select
End Function

' Comitato scelto nella maschera Inizio ("FIN", "UISP" o "" se non leggibile).
' Durante Inizio.Form_Load la maschera risulta caricata ma i controlli non
' sono ancora leggibili (errore 2467): in quel caso restituisce "" e la
' regola verra' ricalcolata subito dopo da Inizio.Form_Activate.
Private Function ComitatoInizio() As String
    On Error GoTo ErroreLettura
    If CurrentProject.AllForms("Inizio").IsLoaded Then
        ComitatoInizio = UCase$(Trim$(CStr(Nz(Forms("Inizio").Controls("Comitato").Value, ""))))
    End If
    Exit Function
ErroreLettura:
    If Err.Number = 2467 Then
        Err.Clear
        ComitatoInizio = ""
        Exit Function
    End If
    Err.Raise Err.Number, "ComitatoInizio", Err.Description
End Function

' -----------------------------------------------------------------------------
' ProfiloFtpApplicativo (revisione 18/12/2026)
'   Profilo FTP da usare per pubblicare i risultati di DBMaster. La chiama
'   UploadFTP del modulo comune modCredenzialiFtp, che e' identico in DBMaster
'   e DBMeeting: la parte diversa tra i due programmi sta qui.
'   Logica di DBMaster (invariata rispetto a prima):
'     FIN  -> TOSCANA   (la provincia e' fissa, PROVINCIA_DEFAULT)
'     UISP -> UISPONLINE
'   Restituisce "" (e il motivo in "motivo") se non si deve caricare nulla.
' -----------------------------------------------------------------------------
Public Function ProfiloFtpApplicativo(ByRef motivo As String) As String
    ' REGOLABILE: province che pubblicano sul sito del comitato toscano.
    Const PROVINCE_TOSCANE As String = "PI,AR,FI,LI,LU,MS,PT,PO,GR,SI"
    ' REGOLABILE: provincia usata per scegliere il profilo (oggi fissa, come prima).
    Const PROVINCIA_DEFAULT As String = "FI"

    motivo = ""
    If Forms!inizio!Comitato = "Fin" And InStr(PROVINCE_TOSCANE, PROVINCIA_DEFAULT) > 0 Then
        ProfiloFtpApplicativo = "TOSCANA"
    Else
        ProfiloFtpApplicativo = "UISPONLINE"
    End If
End Function
