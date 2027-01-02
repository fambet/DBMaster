SELECT DISTINCTROW
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  Staffette.IdGaraLocalità,
  Località.IdLocalità,
  Staffette.CodSocietà,
  Staffette.Passaggio1,
  Staffette.Passaggio2,
  Staffette.Passaggio3,
  Staffette.Piazzamento,
  Società.Società,
  DescSesso.Desc AS DescSesso,
  Staffette.CategoriaStaffetta,
  DescCategorie.DescCategoria,
  Distanze.Descrizione AS DescStaffetta,
  Staffette.Punteggio,
  Staffette.TempoStaffetta,
  IIf(
    [Staffette]![EsitoGara] = 3,
    DescrizioneSqualifica([Staffette]![CodiceSqualifica], ""),
    IIf(
      [TempoStaffetta] > 0,
      Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
      [DescrizioneValidità]![Sigla]
    )
  ) AS TempoGaraTxt,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG1], "00\.")& Format([SecG1], "00\.")& Format([CentG1], "00"),
    ""
  ) AS TempoGaraTxt1,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG2], "00\.")& Format([SecG2], "00\.")& Format([CentG2], "00"),
    ""
  ) AS TempoGaraTxt2,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG3], "00\.")& Format([SecG3], "00\.")& Format([CentG3], "00"),
    ""
  ) AS TempoGaraTxt3,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG4], "00\.")& Format([SecG4], "00\.")& Format([CentG4], "00"),
    ""
  ) AS TempoGaraTxt4,
  IIf(
    [Piazzamento] <> 99,
    [Piazzamento] & ")",
    IIf([valida], "NC", "FG")
  ) AS PiazzamentoTxt,
  [MeetingAtleti]![Atleta] AS Atleta1Txt,
  MeetingAtleti_1!Atleta AS Atleta2Txt,
  MeetingAtleti_2!Atleta AS Atleta3Txt,
  MeetingAtleti_3!Atleta AS Atleta4Txt,
  MeetingAtleti.AnnoNascita AS AnnoNascita1,
  MeetingAtleti_1.AnnoNascita AS AnnoNascita2,
  MeetingAtleti_2.AnnoNascita AS AnnoNascita3,
  MeetingAtleti_3.AnnoNascita AS AnnoNascita4,
  [Distanze]![Descrizione] & " " & [DescSesso]![Desc] & " -- " & [DescCategorie]![DescCategoria] & " (" & [DescCategorie]![DescCategoria2] & ")" AS GaraTxtRisultati,
  IIf(
    [TempoStaffetta] > 0,
    CStr(
      Format([Punteggio], "Standard")
    ),
    IIf(
      [Staffette]![EsitoGara] = 3, "", [DescrizioneValidità]![Sigla]
    )
  ) AS PunteggioTxt,
  DescCategorie.DescCategoria2,
  Società.Regione,
  Regioni.Nazione,
  Staffette.DescStaffettone,
  Staffette.Primato,
  Regioni.Straniera,
  TipoPrimati.SiglaPrimato AS DescPrimatoTxt,
  Staffette.EsitoGara
FROM
  (
    Società
    INNER JOIN Regioni ON Società.Regione = Regioni.Codice
  )
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      Distanze
      INNER JOIN (
        DescSesso
        INNER JOIN (
          GareLocalità
          INNER JOIN (
            DescrizioneValidità
            INNER JOIN (
              DescCategorie
              INNER JOIN (
                (
                  MeetingAtleti AS MeetingAtleti_3
                  INNER JOIN (
                    MeetingAtleti AS MeetingAtleti_2
                    INNER JOIN (
                      MeetingAtleti AS MeetingAtleti_1
                      INNER JOIN (
                        MeetingAtleti
                        INNER JOIN Staffette ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
                      ) ON MeetingAtleti_1.CodiceAtleta = Staffette.CodiceAtleta2
                    ) ON MeetingAtleti_2.CodiceAtleta = Staffette.CodiceAtleta3
                  ) ON MeetingAtleti_3.CodiceAtleta = Staffette.CodiceAtleta4
                )
                INNER JOIN TipoPrimati ON Staffette.Primato = TipoPrimati.IdPrimato
              ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
            ) ON DescrizioneValidità.Opzione = Staffette.EsitoGara
          ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
        ) ON DescSesso.Sesso = Staffette.Sesso
      ) ON Distanze.IdGara = GareLocalità.IdGara
    ) ON (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
    AND (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.CodSocietà) = IIf(
        [Forms]![StampaRiepilogoRisultati]![Società] <> "0",
        [Forms]![StampaRiepilogoRisultati]![Società],
        [Staffette]![CodSocietà]
      )
    )
  );
