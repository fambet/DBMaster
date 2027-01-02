SELECT DISTINCTROW
  Staffette.IdGaraLocalità,
  Vasca.Vasca,
  Località.IdLocalità,
  Località.Località,
  DescCategorie.Ordinamento,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.TempoStaffetta,
  Int([Passaggio1] / 60) AS MinG1,
  IIf(
    [Passaggio2] > 0,
    Int(
      ([Passaggio2] - [Passaggio1]) / 60
    ),
    0
  ) AS MinG2,
  IIf(
    [Passaggio3] > 0,
    Int(
      ([Passaggio3] - [Passaggio2]) / 60
    ),
    0
  ) AS MinG3,
  IIf(
    [Passaggio3] > 0,
    Int(
      ([TempoStaffetta] - [Passaggio3]) / 60
    ),
    0
  ) AS MinG4,
  Int([Passaggio1]) -(
    Int([Passaggio1] / 60)
  ) * 60 AS SecG1,
  IIf(
    [Passaggio2] > 0,
    Int([Passaggio2] - [Passaggio1]) -(
      Int(
        ([Passaggio2] - [Passaggio1]) / 60
      )
    ) * 60,
    0
  ) AS SecG2,
  IIf(
    [Passaggio3] > 0,
    Int([Passaggio3] - [Passaggio2]) -(
      Int(
        ([Passaggio3] - [Passaggio2]) / 60
      )
    ) * 60,
    0
  ) AS SecG3,
  IIf(
    [Passaggio3] > 0,
    Int([TempoStaffetta] - [Passaggio3]) -(
      Int(
        ([TempoStaffetta] - [Passaggio3]) / 60
      )
    ) * 60,
    0
  ) AS SecG4,
  (
    [Passaggio1] - Int([Passaggio1])
  ) * 100 AS CentG1,
  IIf(
    [Passaggio2] > 0,
    (
      ([Passaggio2] - [Passaggio1]) - Int([passaggio2] - [Passaggio1])
    ) * 100,
    0
  ) AS CentG2,
  IIf(
    [passaggio3] > 0,
    (
      ([Passaggio3] - [Passaggio2]) - Int([passaggio3] - [Passaggio2])
    ) * 100,
    0
  ) AS CentG3,
  IIf(
    [Passaggio3] > 0,
    (
      ([TempoStaffetta] - [Passaggio3]) - Int([TempoStaffetta] - [Passaggio3])
    ) * 100,
    0
  ) AS CentG4,
  Staffette.EsitoGara,
  Staffette.Piazzamento,
  Società.Società,
  DescSesso.Desc AS DescSesso,
  DescSesso.DescSessoEng,
  Staffette.Punteggio,
  Staffette.Punteggio2,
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
    [Passaggio1] > 0,
    Format([MinG1], "00\.")& Format([SecG1], "00\.")& Format([CentG1], "00"),
    ""
  ) AS TempoGaraTxt1,
  IIf(
    [Passaggio2] > 0,
    Format([MinG2], "00\.")& Format([SecG2], "00\.")& Format([CentG2], "00"),
    ""
  ) AS TempoGaraTxt2,
  IIf(
    [Passaggio3] > 0,
    Format([MinG3], "00\.")& Format([SecG3], "00\.")& Format([CentG3], "00"),
    ""
  ) AS TempoGaraTxt3,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
    ""
  ) AS TempoGaraTxt4,
  [Località]![Descrizione] AS DescLocaità,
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
  [Distanze]![DescEng] & " " & [DescSessoEng] & " -- " & [DescCategorie]![DescCategoria] & " (" & [DescCategorie]![DescCategoria2] & ")" AS GaraTxtRisultatiEng,
  IIf(
    [TempoStaffetta] > 0,
    CStr(
      Format([Punteggio], "#")
    ),
    IIf(
      [Staffette]![EsitoGara] = 3, "", [DescrizioneValidità]![Sigla]
    )
  ) AS PunteggioTxt,
  Società.Regione,
  Staffette.DescStaffettone,
  IIf(
    [Staffette]![Primato] > 0, "Record " & [TipoPrimati]![SiglaPrimato],
    ""
  ) AS SiglaPrimato,
  IIf(
    [TempiRecord]![TempoRecord] > 0,
    Format(
      Int([TempiRecord]![TempoRecord] / 60),
      "00"
    )& " " & Int(
      [TempiRecord]![TempoRecord] Mod 60
    )& " " & - Int(
      (
        [TempiRecord]![Temporecord] - Int([TempiRecord]![Temporecord])
      ) * -100
    )& " - " & [TempiRecordAtleti]![Atleta] & " - (" & [TempiRecordAtleti]![Annorif] & ")",
    ""
  ) AS RecManif,
  Staffette.PuntiTab
FROM
  Vasca
  INNER JOIN (
    Società
    INNER JOIN (
      (
        MeetingAtleti AS MeetingAtleti_3
        INNER JOIN Categorie AS Categorie_3 ON (
          MeetingAtleti_3.AnnoNascita = Categorie_3.AnnoNascita
        )
        AND (
          Categorie_3.TipoAtleta = MeetingAtleti_3.TipoAtleta
        )
        AND (
          Categorie_3.Sesso = MeetingAtleti_3.Sesso
        )
      )
      INNER JOIN (
        DescCategorie
        INNER JOIN (
          Distanze
          INNER JOIN (
            DescSesso
            INNER JOIN (
              (
                StampaRisultati
                INNER JOIN (
                  Località
                  INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
                ) ON StampaRisultati.IdGaraLocalità = GareLocalità.IdGaraLocalità
              )
              INNER JOIN (
                DescrizioneValidità
                INNER JOIN (
                  (
                    (
                      (
                        (
                          (
                            (
                              MeetingAtleti AS MeetingAtleti_2
                              INNER JOIN (
                                MeetingAtleti AS MeetingAtleti_1
                                INNER JOIN (
                                  MeetingAtleti
                                  INNER JOIN Staffette ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
                                ) ON MeetingAtleti_1.CodiceAtleta = Staffette.CodiceAtleta2
                              ) ON MeetingAtleti_2.CodiceAtleta = Staffette.CodiceAtleta3
                            )
                            INNER JOIN Categorie ON (
                              MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
                            )
                            AND (
                              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
                            )
                            AND (
                              Categorie.Sesso = MeetingAtleti.Sesso
                            )
                          )
                          INNER JOIN Categorie AS Categorie_1 ON (
                            MeetingAtleti_1.AnnoNascita = Categorie_1.AnnoNascita
                          )
                          AND (
                            Categorie_1.TipoAtleta = MeetingAtleti_1.TipoAtleta
                          )
                          AND (
                            Categorie_1.Sesso = MeetingAtleti_1.Sesso
                          )
                        )
                        INNER JOIN Categorie AS Categorie_2 ON (
                          MeetingAtleti_2.AnnoNascita = Categorie_2.AnnoNascita
                        )
                        AND (
                          Categorie_2.TipoAtleta = MeetingAtleti_2.TipoAtleta
                        )
                        AND (
                          Categorie_2.Sesso = MeetingAtleti_2.Sesso
                        )
                      )
                      INNER JOIN TipoPrimati ON Staffette.Primato = TipoPrimati.IdPrimato
                    )
                    LEFT JOIN TempiRecord ON Staffette.IdRecord = TempiRecord.Idrecord
                  )
                  LEFT JOIN TempiRecordAtleti ON TempiRecord.Idrecord = TempiRecordAtleti.IdRecord
                ) ON DescrizioneValidità.Opzione = Staffette.EsitoGara
              ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
            ) ON DescSesso.Sesso = Staffette.Sesso
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
      ) ON MeetingAtleti_3.CodiceAtleta = Staffette.CodiceAtleta4
    ) ON Società.CodSocietà = Staffette.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.EsitoGara) <> 2
    )
    AND (
      (Società.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  );
