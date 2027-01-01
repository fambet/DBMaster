Attribute VB_Name = "modPassaggi"
Option Compare Database
Option Explicit
' =============================================================================
' modPassaggi   (creato il 01/01/2027, richiesta di Fabio)
'
' SCOPO
'   Apre la maschera Passaggi da QUALSIASI maschera e, alla chiusura, riporta
'   alla maschera che l'ha chiesta. Prima la maschera Passaggi e le sue query
'   leggevano l'atleta direttamente da RisultatiConRegistrazione, che quindi
'   doveva essere sempre aperta.
'
' COME FUNZIONA
'   1) chi apre chiama ApriPassaggi indicando atleta, gara e il proprio nome;
'   2) questi dati restano qui, nelle variabili del modulo;
'   3) la maschera Passaggi e le query li leggono con le funzioni pubbliche
'      PassaggiGaraInUso() e PassaggiAtletaInUso().
'
' QUERY CHE USANO QUESTE FUNZIONI (non rinominarle senza cambiare anche loro)
'   QryPassaggi, cmdAggUltimoPassaggio_Atleta,
'   cmdAggTempoPassaggio_Parziale1_Atleta, cmdAggTempoPassaggio_Parziale_Atleta
'
' CHI LA CHIAMA
'   RisultatiConRegistrazione (pulsante Passaggi)
'   RisultatiPerBatteria      (pulsante Passaggi, tasto P, doppio clic su Pass.)
'
' NOTA: se il codice viene interrotto (pulsante Fine di un errore) le variabili
' si azzerano: le query non trovano righe e la maschera Passaggi rifiuta di
' salvare. Basta chiuderla e riaprirla.
' =============================================================================

Private mGara As Long               ' IdGaraLocalità
Private mAtleta As String           ' CodiceAtleta
Private mRegistrazione As Variant   ' MeetingIscrizioni.Registrazione
Private mNome As String             ' nome da mostrare nel piede della maschera
Private mDescGara As String         ' gara da mostrare nel piede della maschera
Private mOrigine As String          ' maschera a cui tornare

' Apre i passaggi di un atleta. origine = nome della maschera che chiama.
' Gli errori tornano a chi chiama, che li registra con GestisciErrore.
Public Sub ApriPassaggi(ByVal idGaraLoc As Long, ByVal codAtleta As String, ByVal numRegistrazione As Variant, _
                        ByVal nomeAtleta As String, ByVal Descgara As String, ByVal origine As String)
    If idGaraLoc = 0 Or Len(codAtleta) = 0 Then
        Beep
        MsgBox "Scegliere prima un atleta.", vbInformation, "Passaggi"
        Exit Sub
    End If
    ' Se fosse rimasta aperta su un altro atleta va chiusa: la query si legge
    ' solo all'apertura.
    If Caricata("Passaggi") Then DoCmd.Close acForm, "Passaggi", acSaveNo
    mGara = idGaraLoc
    mAtleta = codAtleta
    mRegistrazione = numRegistrazione
    mNome = nomeAtleta
    mDescGara = Descgara
    mOrigine = origine
    DoCmd.OpenForm "Passaggi"
End Sub

' ---- valori letti dalle query e dalla maschera Passaggi ----------------------
Public Function PassaggiGaraInUso() As Long
    PassaggiGaraInUso = mGara
End Function

Public Function PassaggiAtletaInUso() As String
    PassaggiAtletaInUso = mAtleta
End Function

Public Function PassaggiRegistrazioneInUso() As Variant
    PassaggiRegistrazioneInUso = mRegistrazione
End Function

Public Function PassaggiNomeInUso() As String
    PassaggiNomeInUso = mNome
End Function

Public Function PassaggiDescGaraInUso() As String
    PassaggiDescGaraInUso = mDescGara
End Function

' Chiamata alla chiusura di Passaggi: riattiva la maschera di provenienza.
' Al ritorno la maschera per batteria si rilegge da sola (Form_Activate).
Public Sub TornaDaPassaggi()
    If Len(mOrigine) = 0 Then Exit Sub
    If Not Caricata(mOrigine) Then Exit Sub
    If mOrigine = "RisultatiConRegistrazione" Then
        ' la scheda non deve rileggere tutto, altrimenti perderebbe l'atleta
        Forms(mOrigine)!RitornoDaPassaggi = True
        Forms(mOrigine)!CercaRegistrazione.SetFocus
    Else
        Forms(mOrigine).SetFocus
    End If
End Sub
