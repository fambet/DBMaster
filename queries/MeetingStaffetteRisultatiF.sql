SELECT DISTINCTROW
  LocalitàTurni.DataI,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.Id,
  Distanze.Gara,
  Staffette.IdGaraLocalità,
  GareLocalità.IdGara,
  DescCategorie.Ordinamento AS OrdineCategorie,
  Vasca.Vasca,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Località.IdLocalità,
  Località.Località,
  Staffette.Registrazione,
  Staffette.TempoStaffetta,
  Staffette.CodSocietà,
  Staffette.MinG,
  Staffette.SecG,
  Staffette.CentG,
  Staffette.CodiceAtleta1,
  Staffette.CodiceAtleta2,
  Staffette.CodiceAtleta3,
  Staffette.CodiceAtleta4,
  Staffette.Passaggio1,
  Staffette.Passaggio2,
  Staffette.Passaggio3,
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
  Località.ProgressivoStaffette,
  Società.Società,
  DescSesso.Desc AS DescSesso,
  DescCategorie.DescCategoria,
  Distanze.Descrizione AS DescStaffetta,
  Località.IdVasca AS VascaImp,
  Staffette.Punteggio,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
    "Squal."
  ) AS TempoGaraTxt,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG1], "00\.")& Format([SecG1], "00\.")& Format([CentG1], "00"),
    "Squal."
  ) AS TempoGaraTxt1,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG2], "00\.")& Format([SecG2], "00\.")& Format([CentG2], "00"),
    "Squal."
  ) AS TempoGaraTxt2,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG3], "00\.")& Format([SecG3], "00\.")& Format([CentG3], "00"),
    "Squal."
  ) AS TempoGaraTxt3,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG4], "00\.")& Format([SecG4], "00\.")& Format([CentG4], "00"),
    "Squal."
  ) AS TempoGaraTxt4,
  Località.Descrizione AS DescLocalità,
  Località.NComunicato,
  IIf(
    [Piazzamento] <> 99, [Piazzamento] & ")",
    "nc"
  ) AS PiazzamentoTxt,
  [MeetingAtleti]![Atleta] AS Atleta1Txt,
  MeetingAtleti_1!Atleta AS Atleta2Txt,
  MeetingAtleti_2!Atleta AS Atleta3Txt,
  MeetingAtleti_3!Atleta AS Atleta4Txt,
  MeetingAtleti.AnnoNascita AS AnnoNascita1,
  MeetingAtleti_1.AnnoNascita AS AnnoNascita2,
  MeetingAtleti_2.AnnoNascita AS AnnoNascita3,
  MeetingAtleti_3.AnnoNascita AS AnnoNascita4,
  Staffette.Min,
  Staffette.Sec,
  Staffette.Cent,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  Categorie.Categoria AS Categoria1,
  Categorie_2.Categoria AS Categoria3,
  Categorie_3.Categoria AS Categoria4,
  Categorie.Età AS Età1,
  Categorie_1.Età AS Età2,
  Categorie_2.Età AS Età3,
  Categorie_3.Età AS Età4,
  [Distanze]![Descrizione] & " " & [DescSesso]![Desc] & " -- " & [DescCategorie]![DescCategoria] AS GaraTxtRisultati,
  IIf(
    [TempoStaffetta] > 0,
    CStr(
      Format([Punteggio], "#")
    ),
    [DescrizioneValidità]![Sigla]
  ) AS PunteggioTxt,
  Staffette.Valida,
  Località.TipoCampionato,
  DescCategorie.DescCategoria2,
  IIf([min] = 0
  And [sec] = 0, 0, 1) AS TempoZero,
  [Età1] + [Età2] + [Età3] + [Età4] AS LimiteInf
FROM
  Vasca
  INNER JOIN (
    Società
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
                    (
                      (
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
                        INNER JOIN Categorie ON MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
                      )
                      INNER JOIN Categorie AS Categorie_1 ON MeetingAtleti_1.AnnoNascita = Categorie_1.AnnoNascita
                    )
                    INNER JOIN Categorie AS Categorie_2 ON MeetingAtleti_2.AnnoNascita = Categorie_2.AnnoNascita
                  )
                  INNER JOIN Categorie AS Categorie_3 ON MeetingAtleti_3.AnnoNascita = Categorie_3.AnnoNascita
                ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
              ) ON DescrizioneValidità.Opzione = Staffette.EsitoGara
            ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
          ) ON DescSesso.Sesso = Staffette.Sesso
        ) ON Distanze.IdGara = GareLocalità.IdGara
      ) ON (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
    ) ON Società.CodSocietà = Staffette.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Società.CodSocietà) Like IIf(
        [Forms]![StampaRiepilogoRisultati]![Società] <> '0',
        [Forms]![StampaRiepilogoRisultati]![Società],
        "*"
      )
    )
  );
