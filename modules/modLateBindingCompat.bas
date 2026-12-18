Attribute VB_Name = "modLateBindingCompat"
Option Compare Database
Option Explicit

'============================================================
' Compatibilita' late binding - Access/DAO/ADO/Office/Scripting
' Scopo: ridurre la dipendenza da riferimenti tipizzati/versionati.
' Le dichiarazioni tipizzate DAO/ADODB/CommandBar/FileSystemObject sono
' sostituite da Object; le costanti che prima arrivavano dalle librerie
' sono definite qui.
'
' MODULO COMUNE (revisione 18/12/2026): file identico in DBMaster e DBCrono.
' Se si aggiunge una costante in un programma, copiare il file uguale
' anche nell'altro. DBMeeting usa invece le sue costanti DBM_ (modDBMCostanti).
'============================================================

'--- Costanti DAO di uso ricorrente nel progetto
Public Const dbOpenTable As Long = 1
Public Const dbOpenDynaset As Long = 2
Public Const dbOpenSnapshot As Long = 4
Public Const dbOpenForwardOnly As Long = 8

Public Const DbFailOnError As Long = 128
' Opzione di Workspace.CommitTrans: scrive subito su disco (usata da DBCrono).
Public Const dbForceOSFlush As Long = 1
Public Const dbSeeChanges As Long = 512
Public Const dbReadOnly As Long = 4

Public Const dbBoolean As Long = 1
Public Const dbByte As Long = 2
Public Const dbInteger As Long = 3
Public Const dbLong As Long = 4
Public Const dbCurrency As Long = 5
Public Const dbSingle As Long = 6
Public Const dbDouble As Long = 7
Public Const dbDate As Long = 8
Public Const dbBinary As Long = 9
Public Const dbText As Long = 10
Public Const dbLongBinary As Long = 11
Public Const dbMemo As Long = 12
Public Const dbGUID As Long = 15
Public Const dbDecimal As Long = 20

Public Const dbRelationUnique As Long = 1
Public Const dbRelationDontEnforce As Long = 2
Public Const dbRelationInherited As Long = 4
Public Const dbRelationUpdateCascade As Long = 256
Public Const dbRelationDeleteCascade As Long = 4096

Public Const dbAutoIncrField As Long = 16

' Attributi TableDef / oggetti DAO
Public Const dbAttachExclusive As Long = 65536
Public Const dbAttachSavePWD As Long = 131072
Public Const dbSystemObject As Long = -2147483646
Public Const dbHiddenObject As Long = 1
Public Const dbAttachedTable As Long = 1073741824
Public Const dbAttachedODBC As Long = 536870912

'--- Costanti ADO di uso ricorrente nel progetto
Public Const adOpenForwardOnly As Long = 0
Public Const adOpenKeyset As Long = 1
Public Const adOpenDynamic As Long = 2
Public Const adOpenStatic As Long = 3

Public Const adLockReadOnly As Long = 1
Public Const adLockPessimistic As Long = 2
Public Const adLockOptimistic As Long = 3
Public Const adLockBatchOptimistic As Long = 4

Public Const adCmdText As Long = 1
Public Const adCmdTable As Long = 2
Public Const adCmdStoredProc As Long = 4
Public Const adCmdUnknown As Long = 8
Public Const adCmdFile As Long = 256
Public Const adCmdTableDirect As Long = 512

Public Const adStateOpen As Long = 1
Public Const adUseServer As Long = 2
Public Const adUseClient As Long = 3

'--- Costanti di Scripting.FileSystemObject (metodo OpenTextFile)
'    Servono dopo la rimozione del riferimento "Windows Script Host Object Model":
'    prima arrivavano dalla libreria, ora sono definite qui.
Public Const ForReading As Long = 1     ' apertura in sola lettura
Public Const ForWriting As Long = 2     ' apertura in scrittura (sovrascrive)
Public Const ForAppending As Long = 8   ' apertura in aggiunta in fondo al file

'--- Costanti Office CommandBar di uso ricorrente
Public Const msoControlButton As Long = 1
Public Const msoControlPopup As Long = 10
Public Const msoButtonCaption As Long = 2

' Tipi campo DAO - campi complessi Access/ACE
Public Const dbAttachment As Long = 101
Public Const dbComplexByte As Long = 102
Public Const dbComplexInteger As Long = 103
Public Const dbComplexLong As Long = 104
Public Const dbComplexSingle As Long = 105
Public Const dbComplexDouble As Long = 106
Public Const dbComplexGUID As Long = 107
Public Const dbComplexDecimal As Long = 108
Public Const dbComplexText As Long = 109

'--- Factory late binding per ADO
Public Function NewADORecordset() As Object
    Set NewADORecordset = CreateObject("ADODB.Recordset")
End Function

Public Function NewADOCommand() As Object
    Set NewADOCommand = CreateObject("ADODB.Command")
End Function

Public Function NewADOConnection() As Object
    Set NewADOConnection = CreateObject("ADODB.Connection")
End Function

'--- Factory late binding per Scripting / WScript
Public Function NewFileSystemObject() As Object
    Set NewFileSystemObject = CreateObject("Scripting.FileSystemObject")
End Function

Public Function NewWScriptShell() As Object
    Set NewWScriptShell = CreateObject("WScript.Shell")
End Function

'--- Accesso DAO senza dichiarazioni DAO tipizzate
Public Function DbCorrente() As Object
    Set DbCorrente = CurrentDb
End Function

Public Function DaoEngine() As Object
    Set DaoEngine = Application.DBEngine
End Function

Public Function DaoWorkspace(Optional ByVal index As Long = 0) As Object
    Set DaoWorkspace = Application.DBEngine.Workspaces(index)
End Function
