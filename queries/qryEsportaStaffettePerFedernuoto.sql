SELECT DISTINCTROW
  Staffette.Registrazione,
  Distanze.CodiceFin,
  CategoriaFin.CategoriaFin AS Categoria,
  IIf(
    [GareLocalità]![Sesso] = "Z", "X",
    [GareLocalità]![Sesso]
  ) AS Sesso,
  Null AS AnnoDa,
  Null AS AnnoA,
  GareLocalità.Livello,
  "N" AS WildCard,
  Null AS CodiceRegione,
  Null AS Cognome,
  Null AS Nome,
  Left(Staffette!CodSocietà, 3) AS CodRegSocietà,
  IIf(
    Staffette!CodSocietà Not Like "*x*",
    Right(Staffette!CodSocietà, 6),
    "000000"
  ) AS CodProgSocietà,
  Società.Società,
  Staffette.ProgressivoSocietà,
  Null AS ProgressivoStaffettista,
  Format([Min], "00")& Format([Sec], "00")& Format([Cent], "00") AS TempoIscrizione,
  Null AS Batteria,
  Null AS Corsia,
  Format([MinG], "00")& Format([SecG], "00")& Format([CentG], "00") AS TempoRisultato,
  GareLocalità.TipoCrono AS Cronometraggio,
  IIf(
    [Forms]![Inizio]![Comitato] <> "FIN"
    And [Staffette]![EsitoGara] = 3
    And [Staffette]![CodiceSqualifica] = 9,
    "R", [DescrizioneValidità]![SiglaFin]
  ) AS Status,
  IIf(
    [Staffette]![EsitoGara] <> 3
    Or [Staffette]![CodiceSqualifica] = 0,
    "",
    IIf(
      [Forms]![Inizio]![Comitato] = "FIN",
      [Squalifiche]![Sigla],
      IIf(
        [Staffette]![CodiceSqualifica] = 9,
        "", [Squalifiche]![Squalifica]
      )
    )
  ) AS Motivazione_squalifica,
  "R" AS TipoRisultato,
  Null AS Passaggio,
  Località.Descrizione AS DescLocalità,
  Format([DataI], "yyyymmdd") AS DataGara,
  "" AS OraGara,
  GareLocalità.IdVasca,
  Format(Località!Località, ">") AS Località,
  Staffette.Piazzamento,
  Format([MinG1], "00")& Format([SecG1], "00")& Format([CentG1], "00") AS Tempo1,
  Format([MinG2], "00")& Format([SecG2], "00")& Format([CentG2], "00") AS Tempo2,
  Format([MinG3], "00")& Format([SecG3], "00")& Format([CentG3], "00") AS Tempo3,
  Format([MinG4], "00")& Format([SecG4], "00")& Format([CentG4], "00") AS Tempo4,
  1 AS TipoComitato,
  Format(
    Località!DataManifestazione, "ddmmyyyy"
  ) AS DataManifestazione,
  GareLocalità.IdGara,
  Forms!Inizio!Stagione AS Stagione,
  GareLocalità.TrasferimentoFin,
  Int([Passaggio1] / 60) AS MinG1,
  Int([Passaggio2] / 60) AS MinG2,
  Int([Passaggio3] / 60) AS MinG3,
  Staffette.MinG AS MinG4,
  Int([Passaggio1]) -(
    Int([Passaggio1] / 60)
  ) * 60 AS SecG1,
  Int([Passaggio2]) -(
    Int([Passaggio2] / 60)
  ) * 60 AS SecG2,
  Int([Passaggio3]) -(
    Int([Passaggio3] / 60)
  ) * 60 AS SecG3,
  Staffette.SecG AS SecG4,
  CInt(
    Format(
      (
        [Passaggio1] - Int([Passaggio1])
      ) * 100,
      "00"
    )
  ) AS CentG1,
  CInt(
    Format(
      (
        [Passaggio2] - Int([Passaggio2])
      ) * 100,
      "00"
    )
  ) AS CentG2,
  CInt(
    Format(
      (
        [Passaggio3] - Int([Passaggio3])
      ) * 100,
      "00"
    )
  ) AS CentG3,
  Staffette.CentG AS CentG4,
  IIf([Staffette]![Valida], "", "S") AS Fuori_classifica,
  IIf(
    [Punteggio] > 200,
    Format([Staffette]![Punteggio], "#.00")
  ) AS Punteggio_ottenuto
FROM
  Vasca
  INNER JOIN (
    Società
    INNER JOIN (
      LocalitàTurni
      INNER JOIN (
        (
          DescCategorie
          INNER JOIN CategoriaFin ON DescCategorie.Categoria = CategoriaFin.Categoria
        )
        INNER JOIN (
          Distanze
          INNER JOIN (
            DescSesso
            INNER JOIN (
              (
                Località
                INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
              )
              INNER JOIN (
                (
                  DescrizioneValidità
                  INNER JOIN Staffette ON DescrizioneValidità.Opzione = Staffette.EsitoGara
                )
                INNER JOIN Squalifiche ON Staffette.CodiceSqualifica = Squalifiche.CodiceSqualifica
              ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
            ) ON DescSesso.Sesso = Staffette.Sesso
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
      ) ON (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
      AND (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
    ) ON Società.CodSocietà = Staffette.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.Valida) = True
    )
    AND (
      (GareLocalità.Turno) = IIf(
        [forms]![Inizio]![TurnoEspCsv] > 0,
        [forms]![Inizio]![TurnoEspCsv],
        [GareLocalità]![Turno]
      )
    )
    AND (
      (Staffette.Esportabile) = True
    )
    AND (
      (Staffette.GaraAssente) = False
    )
  );
