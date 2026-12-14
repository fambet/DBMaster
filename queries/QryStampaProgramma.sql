SELECT
  IIf(
    (
      Len(
        Nz(
          [MeetingAtleti].[CodiceAtleta],
          ""
        )
      ) Between 1
      And 12
      And UCase(
        Left(
          Nz(
            [MeetingAtleti].[CodiceAtleta],
            ""
          ),
          1
        )
      ) Not In ("X", "Y")
      And [MeetingAtleti].[CodiceAtleta] <> Nz(
        DLookUp("CodiceFittizio", "DimCodici"),
        ""
      )
    ),
    [MeetingIscrizioni]![CodiceAtleta],
    ""
  ) AS CodiceAtletaProgramma,
  MeetingAtleti![Atleta] & IIf(
    [Località]![ClassificaVeterani]
    And [MeetingAtleti]![Veterano],
    " --  UNVS", ""
  ) AS Atleta,
  IIf(
    [Località]![Internazionale], [Vasca]![VascaEng],
    [Vasca]![Vasca]
  ) AS Vasca,
  Categorie.Categoria,
  DescCategorie.DescCategoria,
  [DescSesso]![Desc] AS DescSesso,
  MeetingAtleti.Sesso,
  Società.Società,
  Distanze.Descrizione AS DescGara,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  LocalitàTurni.DataI,
  MeetingAtleti.AnnoNascita,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  LocalitàTurni.Periodo,
  LocalitàTurni.AperturaVasca,
  LocalitàTurni.InizioGare,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  IIf(
    [DescCategorie_1]![DescCategoria] = "-----",
    IIf(
      [GareLocalità]![Sesso] = "z", [Distanze]![Descrizione],
      [Distanze]![Descrizione] & " " & [DescSesso]
    ),
    IIf(
      [GareLocalità]![Sesso] = "z", [Distanze]![Descrizione] & " " & [DescCategorie_1]![DescCategoria],
      [Distanze]![Descrizione] & " " & [DescCategorie_1]![DescCategoria] & " " & [DescSesso]
    )
  ) AS GaraTxtProgramma,
  IIf(
    [GareLocalità]![Sesso] = "z", [Distanze]![DescEng] & " - (" & [Distanze]![Descrizione] & ")",
    [Distanze]![DescEng] & " " & [DescSesso]![DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")"
  ) AS GaraTxtProgrammaEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  MeetingIscrizioni.Serie AS Batteria,
  [Batteria] & "/" & [Corsia] AS SerieCorsia,
  LocalitàTurni.Titolo,
  MeetingIscrizioni.OrdineTempoIscrizione,
  Regioni.Nazione,
  Regioni.Codice AS Regione,
  MeetingAtleti.Veterano,
  Distanze.Staffetta,
  MeetingIscrizioni.IdLocalità,
  MeetingIscrizioni.IdGaraLocalità,
  Società.CodSocietà,
  "" AS AtletiStaffetta,
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.Corsia,
  IIf(
    [Forms]![ProgrammaGareMeeting]![ColonnaCorsia],
    [Corsia], [OrdineTempoIscrizione]
  ) + 0 AS Ordine,
  IIf(
    [Forms]![ProgrammaGareMeeting]![ColonnaCorsia],
    [MeetingIscrizioni!SerieCrono],
    0
  ) AS SerieCronoStampa,
  LocalitàTurni.Note
FROM
  (
    Vasca
    INNER JOIN (
      Regioni
      INNER JOIN (
        (
          Località
          INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
        )
        INNER JOIN (
          DescCategorie
          INNER JOIN (
            Distanze
            INNER JOIN (
              (
                (
                  DescSesso
                  INNER JOIN GareLocalità ON DescSesso.Sesso = GareLocalità.Sesso
                )
                INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
              )
              INNER JOIN (
                Società
                INNER JOIN (
                  (
                    Categorie
                    INNER JOIN MeetingAtleti ON (
                      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
                    )
                    AND (
                      Categorie.Sesso = MeetingAtleti.Sesso
                    )
                    AND (
                      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
                    )
                  )
                  INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
                ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
              ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
            ) ON Distanze.IdGara = GareLocalità.IdGara
          ) ON DescCategorie.Categoria = Categorie.Categoria
        ) ON (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
        AND (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
      ) ON Regioni.Codice = Società.CodRegSocietà
    ) ON Vasca.IdVasca = GareLocalità.IdVasca
  )
  INNER JOIN DescCategorie AS DescCategorie_1 ON GareLocalità.Categoria = DescCategorie_1.Categoria
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
  )
ORDER BY
  GareLocalità.GaraNum,
  MeetingIscrizioni.OrdineTempoIscrizione;
UNION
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
  qryStaffette_pg.Serie,
  "" AS SerieCorsia,
  "" AS Titolo,
  qryStaffette_pg.OrdineTempoIscrizione,
  Regioni.Nazione,
  Regioni.Codice AS Regione,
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
  ) AS SerieCronoStampa,
  LocalitàTurni.Note
FROM
  Regioni
  INNER JOIN (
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
  ) ON Regioni.Codice = Società.CodRegSocietà
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (qryStaffette_pg.GaraAssente) = False
    )
  );
