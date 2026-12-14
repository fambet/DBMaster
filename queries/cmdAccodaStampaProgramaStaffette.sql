INSERT INTO StampaProgramma_temp (
  CodiceAtletaProgramma, Atleta, Vasca,
  Categoria, DescCategoria, DescSesso,
  Sesso, Società, DescGara, Turno, GaraNum,
  DataI, AnnoNascita, DescLocalità,
  Località, Periodo, AperturaVasca,
  InizioGare, TempoIscrizioneTxt,
  GaraTxtProgramma, GaraTxtProgrammaEng,
  GaraTurno, Batteria, Corsia, SerieCorsia,
  Titolo, OrdineTempoIscrizione, Nazione,
  Regione, Veterano, Staffetta, IdLocalità,
  IdGaraLocalità, CodSocietà, AtletiStaffetta,
  SerieCrono, Corsia, Ordine, SerieCronoStampa
)
SELECT
  "" AS CodiceAtletaProgramma,
  Società.Società AS Atleta,
  "" AS Vasca,
  qryStaffette_pg.CategoriaStaffetta AS Categoria,
  DescCategorie.DescCategoria,
  DescSesso.Desc AS DescSesso,
  qryStaffette_pg.Sesso,
  "" AS Società,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  ) AS DescGara,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  LocalitàTurni.DataI,
  "" AS AnnoNascita,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  LocalitàTurni.Periodo,
  LocalitàTurni.AperturaVasca,
  LocalitàTurni.InizioGare,
  qryStaffette_pg.TempoIscrizioneTxt,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  )& " " & IIf(
    [Staffette]![Sesso] = "Z", "", [DescSesso]
  ) AS GaraTxtProgramma,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mixed Relay"
    ),
    [Distanze]![DescEng]
  )& " " & IIf(
    [Staffette]![Sesso] = "Z", "", [DescSessoEng]
  )& " - (" & IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  )& " " & IIf(
    [Staffette]![Sesso] = "Z", "", [DescSesso]
  )& ")" AS GaraTxtProgrammaEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  "" AS Batteria,
  "" AS Corsia,
  "" AS SerieCorsia,
  "" AS Titolo,
  qryStaffette_pg.OrdineTempoIscrizione,
  Regioni.Nazione,
  Società.CodRegSocietà AS Regione,
  0 AS Veterano,
  Distanze.Staffetta,
  Località.IdLocalità,
  qryStaffette_pg.IdGaraLocalità,
  qryStaffette_pg.CodSocietà,
  qryStaffette_pg.AtletiStaffetta,
  qryStaffette_pg.SerieCrono,
  qryStaffette_pg.Corsia,
  IIf(
    [Forms]![ProgrammaGareMeeting]![ColonnaCorsia],
    [Corsia], [OrdineTempoIscrizione]
  ) + 0 AS Ordine,
  IIf(
    [Forms]![ProgrammaGareMeeting]![ColonnaCorsia],
    [SerieCrono], 0
  ) AS SerieCronoStampa
FROM
  (
    LocalitàTurni
    INNER JOIN (
      Distanze
      INNER JOIN (
        (
          (
            DescSesso
            INNER JOIN (
              Società
              INNER JOIN (
                (
                  Località
                  INNER JOIN (
                    GareLocalità
                    INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
                  ) ON Località.IdLocalità = GareLocalità.IdLocalità
                )
                INNER JOIN qryStaffette_pg ON GareLocalità.IdGaraLocalità = qryStaffette_pg.IdGaraLocalità
              ) ON Società.CodSocietà = qryStaffette_pg.CodSocietà
            ) ON DescSesso.Sesso = qryStaffette_pg.Sesso
          )
          INNER JOIN DescCategorie ON qryStaffette_pg.CategoriaStaffetta = DescCategorie.Categoria
        )
        INNER JOIN DescrizioneValidità ON qryStaffette_pg.EsitoGara = DescrizioneValidità.Opzione
      ) ON Distanze.IdGara = GareLocalità.IdGara
    ) ON (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
    AND (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
  )
  LEFT JOIN Regioni ON Società.CodRegSocietà = Regioni.Codice
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (qryStaffette_pg.GaraAssente) = False
    )
  );
