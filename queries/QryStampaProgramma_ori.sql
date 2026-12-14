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
    [GareLocalità]![Sesso] = "z", [Distanze]![Descrizione],
    [Distanze]![Descrizione] & " " & [DescSesso]
  ) AS GaraTxtProgramma,
  IIf(
    [GareLocalità]![Sesso] = "z", [Distanze]![DescEng] & " - (" & [Distanze]![Descrizione] & ")",
    [Distanze]![DescEng] & " " & [DescSesso]![DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")"
  ) AS GaraTxtProgrammaEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  MeetingIscrizioni.SerieCrono AS Batteria,
  MeetingIscrizioni.Corsia,
  [Batteria] & "/" & [Corsia] AS SerieCorsia,
  LocalitàTurni.Titolo,
  MeetingIscrizioni.OrdineTempoIscrizione,
  Regioni.Nazione,
  Regioni.Codice AS Regione,
  MeetingAtleti.Veterano,
  Distanze.Staffetta,
  MeetingIscrizioni.IdLocalità,
  MeetingIscrizioni.IdGaraLocalità,
  Società.CodSocietà
FROM
  (
    Vasca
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
              DescSesso
              INNER JOIN GareLocalità ON DescSesso.Sesso = GareLocalità.Sesso
            )
            INNER JOIN (
              (
                Società
                INNER JOIN Regioni ON Società.CodRegSocietà = Regioni.Codice
              )
              INNER JOIN (
                (
                  Categorie
                  INNER JOIN MeetingAtleti ON (
                    Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
                  )
                  AND (
                    Categorie.Sesso = MeetingAtleti.Sesso
                  )
                  AND (
                    Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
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
    ) ON Vasca.IdVasca = GareLocalità.IdVasca
  )
  INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.GaraNum,
  MeetingIscrizioni.OrdineTempoIscrizione;
UNION
SELECT
  "" AS CodiceAtletaProgramma,
  Società.Società AS Atleta,
  Vasca.Vasca,
  Staffette.CategoriaStaffetta AS Categoria,
  DescCategorie.DescCategoria,
  DescSesso.Desc AS DescSesso,
  Staffette.Sesso,
  "" AS Società,
  Distanze.Descrizione AS DescGara,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  LocalitàTurni.DataI,
  "" AS AnnoNascita,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  LocalitàTurni.Periodo,
  LocalitàTurni.AperturaVasca,
  LocalitàTurni.InizioGare,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  [Distanze]![Descrizione] & " " & [DescSesso] AS GaraTxtProgramma,
  [Distanze]![DescEng] & " " & [DescSesso]![DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")" AS GaraTxtProgrammaEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  "" AS Batteria,
  "" AS Corsia,
  "" AS SerieCorsia,
  LocalitàTurni.Titolo,
  Staffette.OrdineTempoIscrizione,
  Regioni.Nazione,
  Regioni.Codice AS Regione,
  0 AS Veterano,
  Distanze.Staffetta,
  Località.IdLocalità,
  Staffette.IdGaraLocalità,
  Staffette.CodSocietà
FROM
  (
    Vasca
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
            DescSesso
            INNER JOIN (
              GareLocalità
              INNER JOIN (
                DescrizioneValidità
                INNER JOIN (
                  (
                    Società
                    INNER JOIN Regioni ON Società.CodRegSocietà = Regioni.Codice
                  )
                  INNER JOIN Staffette ON Società.CodSocietà = Staffette.CodSocietà
                ) ON DescrizioneValidità.Opzione = Staffette.EsitoGara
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
    ) ON Vasca.IdVasca = GareLocalità.IdVasca
  )
  INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
