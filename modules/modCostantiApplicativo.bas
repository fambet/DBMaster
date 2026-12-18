Attribute VB_Name = "modCostantiApplicativo"
Option Compare Database
Option Explicit

' Nome della CommandBar principale di DBNuoto
Public Const NOME_BARRA_MENU As String = "Barra menu DBNuoto"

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
