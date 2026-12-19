Attribute VB_Name = "modReportToPDF"
Option Compare Database
Option Explicit
#If VBA7 Then
    Public Declare PtrSafe Function ConvertUncompressedSnapshot Lib "StrStorage.dll" _
    (ByVal UnCompressedSnapShotName As String, _
    ByVal OutputPDFname As String, _
    Optional ByVal CompressionLevel As Long = 0, _
    Optional ByVal PasswordOwner As String = "", _
    Optional ByVal PasswordOpen As String = "", _
    Optional ByVal PasswordRestrictions As Long = 0, _
    Optional PDFNoFontEmbedding As Long = 0 _
    ) As Boolean
#Else
    Public Declare Function ConvertUncompressedSnapshot Lib "StrStorage.dll" _
    (ByVal UnCompressedSnapShotName As String, _
    ByVal OutputPDFname As String, _
    Optional ByVal CompressionLevel As Long = 0, _
    Optional ByVal PasswordOwner As String = "", _
    Optional ByVal PasswordOpen As String = "", _
    Optional ByVal PasswordRestrictions As Long = 0, _
    Optional PDFNoFontEmbedding As Long = 0 _
    ) As Boolean
#End If

' For debugging with Visual C++
'Lib "C:\VisualCsource\Debug\StrStorage.dll"
#If VBA7 Then
    Private Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" ( _
    ByVal lpLibFileName As String) As LongPtr
#Else
    Private Declare Function LoadLibrary Lib "kernel32" _
    Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
#End If

#If VBA7 Then
    Private hLibDynaPDF As LongPtr
    Private hLibStrStorage As LongPtr
    Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As LongPtr) As Long
#Else
    Private hLibDynaPDF As Long
    Private hLibStrStorage As Long
    Private Declare Function FreeLibrary Lib "kernel32" _
    (ByVal hLibModule As Long) As Long
#End If

#If VBA7 Then
    Private Declare PtrSafe Function GetTempPath Lib "kernel32" Alias "GetTempPathA" ( _
    ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
#Else
    Private Declare Function GetTempPath Lib "kernel32" _
    Alias "GetTempPathA" (ByVal nBufferLength As Long, _
    ByVal lpBuffer As String) As Long
#End If

#If VBA7 Then
    Private Declare PtrSafe Function GetTempFileName Lib "kernel32" Alias "GetTempFileNameA" ( _
    ByVal lpszPath As String, _
    ByVal lpPrefixString As String, _
    ByVal wUnique As Long, _
    ByVal lpTempFileName As String) As Long
#Else
    Private Declare Function GetTempFileName _
    Lib "kernel32" Alias "GetTempFileNameA" _
    (ByVal lpszPath As String, _
    ByVal lpPrefixString As String, _
    ByVal wUnique As Long, _
    ByVal lpTempFileName As String) As Long
#End If

#If VBA7 Then
    Private Declare PtrSafe Function SetupDecompressOrCopyFile _
    Lib "setupAPI" _
    Alias "SetupDecompressOrCopyFileA" ( _
    ByVal SourceFileName As String, _
    ByVal TargetFileName As String, _
    ByVal CompressionType As Integer) As Long
#Else
    Private Declare Function SetupDecompressOrCopyFile _
    Lib "setupAPI" _
    Alias "SetupDecompressOrCopyFileA" ( _
    ByVal SourceFileName As String, _
    ByVal TargetFileName As String, _
    ByVal CompressionType As Integer) As Long
#End If

#If VBA7 Then
    Private Declare PtrSafe Function SetupGetFileCompressionInfo _
    Lib "setupAPI" _
    Alias "SetupGetFileCompressionInfoA" ( _
    ByVal SourceFileName As String, _
    TargetFileName As String, _
    SourceFileSize As Long, _
    DestinationFileSize As Long, _
    CompressionType As Integer _
    ) As Long
#Else
    Private Declare Function SetupGetFileCompressionInfo _
    Lib "setupAPI" _
    Alias "SetupGetFileCompressionInfoA" ( _
    ByVal SourceFileName As String, _
    TargetFileName As String, _
    SourceFileSize As Long, _
    DestinationFileSize As Long, _
    CompressionType As Integer _
    ) As Long
#End If

'Compression types
Private Const FILE_COMPRESSION_NONE = 0
Private Const FILE_COMPRESSION_WINLZA = 1
Private Const FILE_COMPRESSION_MSZIP = 2

Private Const Pathlen = 256
Private Const MaxPath = 256


' Allow user to set FileName instead
' of using API Temp Filename or
' popping File Dialog Window
Private mSaveFileName As String

' Full path and name of uncompressed SnapShot file
Private mUncompressedSnapFile As String

' Name of the Report we ' working with
Private mReportName As String

' Instance returned from LoadLibrary calls


Public Function ConvertReportToPDF( _
Optional RptName As String = "", _
Optional SnapshotName As String = "", _
Optional OutputPDFname As String = "", _
Optional ShowSaveFileDialog As Boolean = False, _
Optional StartPDFViewer As Boolean = True, _
Optional CompressionLevel As Long = 0, _
Optional PasswordOwner As String = "", _
Optional PasswordOpen As String = "", _
Optional PasswordRestrictions As Long = 0, _
Optional PDFNoFontEmbedding As Long = 0 _
) As Boolean


Dim s As String
Dim blRet As Boolean
Dim strPath  As String
Dim strPathandFileName  As String
Dim strEMFUncompressed As String

Dim sOutFile As String
Dim lngRet As Long
Dim versione As Integer
versione = Left(Application.Version, 2)
' Let's see if the DynaPDF.DLL is available.
If versione > 12 Then
    If Len(OutputPDFname & vbNullString) = 0 Then
        strPath = Space(Pathlen)
        lngRet = GetTempPath(Pathlen, strPath)
        strPath = Left(strPath, lngRet) & Chr(0)
        sOutFile = GetUniqueFilename(strPath, "SNP" & Chr(0), "PDF")
    Else
        sOutFile = OutputPDFname
    End If
    DoCmd.OutputTo acOutputReport, RptName, "PDFFormat(*.pdf)", sOutFile
Else
    blRet = LoadLib()
    If blRet = False Then
        ' Cannot find DynaPDF.dll or StrStorage.dll file
        Exit Function
    End If

    On Error GoTo ERR_CREATSNAP


    ' Init our string buffer
    strPath = Space(Pathlen)

    'Save the ReportName to a local var
    mReportName = RptName

    ' Let's kill any existing Temp SnapShot file
    If Len(mUncompressedSnapFile & vbNullString) > 0 Then
        Kill mUncompressedSnapFile
        mUncompressedSnapFile = ""
    End If

    ' If we have been passed the name of a Snapshot file then
    ' skip the Snapshot creation process below
    If Len(SnapshotName & vbNullString) = 0 Then

        ' Make sure we were passed a ReportName
        If Len(RptName & vbNullString) = 0 Then
            ' No valid parameters - FAIL AND EXIT!!
            ConvertReportToPDF = ""
            Exit Function
        End If

        ' Get the Systems Temp path
        ' Returns Length of path(num characters in path)
        lngRet = GetTempPath(Pathlen, strPath)
        ' Chop off NULLS and trailing "\"
        strPath = Left(strPath, lngRet) & Chr(0)

        ' Now need a unique Filename
        ' locked from a previous aborted attemp.
        ' Needs more work!
        strPathandFileName = GetUniqueFilename(strPath, "SNP" & Chr(0), "snp")

        ' Export the selected Report to SnapShot format
        DoCmd.OutputTo acOutputReport, RptName, "Snapshot Format", _
           strPathandFileName
        ' Make sure the process has time to complete
        DoEvents

    Else
        strPathandFileName = SnapshotName

    End If

    ' Let's decompress into same filename but change type to ".tmp"
    'strEMFUncompressed = Mid(strPathandFileName, 1, Len(strPathandFileName) - 3)
    'strEMFUncompressed = strEMFUncompressed & "tmp"
    Dim sPath As String * 512
    lngRet = GetTempPath(512, sPath)

    strEMFUncompressed = GetUniqueFilename(sPath, "SNP", "tmp")

    lngRet = SetupDecompressOrCopyFile(strPathandFileName, strEMFUncompressed, 0&)

    If lngRet <> 0 Then
        Err.Raise vbObjectError + 525, "ConvertReportToPDF.SetupDecompressOrCopyFile", _
        "Sorry...cannot Decompress SnapShot File" & vbCrLf & _
        "Please select a different Report to Export"
    End If

    ' Set our uncompressed SnapShot file name var
    mUncompressedSnapFile = strEMFUncompressed

    ' Remember to Cleanup our Temp SnapShot File if we were NOT passed the
    ' Snapshot file as the optional param
    If Len(SnapshotName & vbNullString) = 0 Then
        Kill strPathandFileName
    End If


    If Len(OutputPDFname & vbNullString) = 0 Then
        sOutFile = mID(strPathandFileName, 1, Len(strPathandFileName) - 3)
        sOutFile = sOutFile & "PDF"
    Else
        sOutFile = OutputPDFname
    End If


    ' Call our function in the StrStorage DLL
    ' Note the Compression and Password params are not hooked up yet.
    blRet = ConvertUncompressedSnapshot(mUncompressedSnapFile, sOutFile, _
    CompressionLevel, PasswordOwner, PasswordOpen, PasswordRestrictions, PDFNoFontEmbedding)

    If blRet = False Then
    Err.Raise vbObjectError + 526, "ConvertReportToPDF.ConvertUncompressedSnaphot", _
        "Sorry...damaged SnapShot File" & vbCrLf & _
        "Please select a different Report to Export"
    End If

    ' Do we open new PDF in registered PDF viewer on this system?
End If
If StartPDFViewer = True Then
    ShellExecute Application.hWndAccessApp, "open", sOutFile, vbNullString, vbNullString, 1
End If

' Success
ConvertReportToPDF = True


EXIT_CREATESNAP:

' Let's kill any existing Temp SnapShot file
'If Len(mUncompressedSnapFile & vbNullString) > 0 Then
     On Error Resume Next
   Kill mUncompressedSnapFile
    mUncompressedSnapFile = ""
'End If

' If we aready loaded then free the library
If hLibStrStorage <> 0 Then
    hLibStrStorage = FreeLibrary(hLibStrStorage)
End If

If hLibDynaPDF <> 0 Then
    hLibDynaPDF = FreeLibrary(hLibDynaPDF)
End If

Exit Function

ERR_CREATSNAP:
MsgBox Err.Description, vbOKOnly, Err.Source & ":" & Err.Number
mUncompressedSnapFile = ""
ConvertReportToPDF = False
Resume EXIT_CREATESNAP

End Function



Private Function LoadLib() As Boolean
Dim s As String
Dim blRet As Boolean

On Error Resume Next

LoadLib = False

' If we aready loaded then free the library
If hLibDynaPDF <> 0 Then
    hLibDynaPDF = FreeLibrary(hLibDynaPDF)
End If


' Our error string
s = "Sorry...cannot find the DynaPDF.dll file" & vbCrLf
s = s & "Please copy the DynaPDF.dll file to your Windows System32 folder or into the same folder as this Access MDB."

' OK Try to load the DLL assuming it is in the Window System folder
hLibDynaPDF = LoadLibrary("DynaPDF.dll")
If hLibDynaPDF = 0 Then
    ' See if the DLL is in the same folder as this MDB
    ' CurrentDB works with both A97 and A2K or higher
    hLibDynaPDF = LoadLibrary(CurrentDBDir() & "DynaPDF.dll")
    If hLibDynaPDF = 0 Then
        MsgBox s, vbOKOnly, "MISSING DynaPDF.dll FILE"
        LoadLib = False
        Exit Function
    End If
End If


' Our error string
s = "Sorry...cannot find the StrStorage.dll file" & vbCrLf
s = s & "Please copy the StrStorage.dll file to your Windows System32 folder or into the same folder as this Access MDB."

' ** Commented out for Debugging only - Must be active
' ***************************************************************************
'
' OK Try to load the DLL assuming it is in the Window System folder
hLibStrStorage = LoadLibrary("StrStorage.dll")
If hLibStrStorage = 0 Then
    ' See if the DLL is in the same folder as this MDB
    ' CurrentDB works with both A97 and A2K or higher
    hLibStrStorage = LoadLibrary(CurrentDBDir() & "StrStorage.dll")
    If hLibStrStorage = 0 Then
        MsgBox s, vbOKOnly, "MISSING StrStorage.dll FILE"
        Exit Function
    End If
End If


' RETURN SUCCESS
LoadLib = True
End Function


'******************** Code Begin ****************
'Code courtesy of
'Terry Kreft & Ken Getz
'
Private Function CurrentDBDir() As String
Dim strDBPath As String
Dim strDBFile As String
    strDBPath = CurrentDb.Name
    strDBFile = Dir(strDBPath)
    CurrentDBDir = Left$(strDBPath, Len(strDBPath) - Len(strDBFile))
End Function
'******************** Code End ****************

Private Function GetUniqueFilename(Optional path As String = "", _
Optional PREFIX As String = "", _
Optional UseExtension As String = "") _
As String

' originally Posted by Terry Kreft
' to: comp.Databases.ms -Access
' Subject:  Re: Creating Unique filename ??? (Dev code)
' Date: 01/15/2000
' Author: Terry Kreft <terry.kreft@mps.co.uk>

' SL Note: Input strings must be NULL terminated.
' Here it is done by the calling function.

  Dim wUnique As Long
  Dim lpTempFileName As String
  Dim lngRet As Long

  wUnique = 0
  If path = "" Then path = CurDir
  lpTempFileName = String(MaxPath, 0)
  lngRet = GetTempFileName(path, PREFIX, _
                            wUnique, lpTempFileName)

  lpTempFileName = Left(lpTempFileName, _
                        InStr(lpTempFileName, Chr(0)) - 1)
  Call Kill(lpTempFileName)
  If Len(UseExtension) > 0 Then
    lpTempFileName = Left(lpTempFileName, Len(lpTempFileName) - 3) & UseExtension
  End If
  GetUniqueFilename = lpTempFileName
End Function
