SELECT
  MeetingIscrizioni.CodiceAtleta,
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
  MeetingAtleti.Atleta,
  [Atleta] & IIf(
    [Località]![ClassificaVeterani]
    And [MeetingAtleti]![Veterano],
    " --  UNVS", ""
  ) AS Atleta2,
  Vasca.IdVasca,
  IIf(
    [Località]![Internazionale], [Vasca]![VascaEng],
    [Vasca]![Vasca]
  ) AS Vasca,
  Categorie.Categoria,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    0, [Categorie]![Categoria]
  ) AS CategoriaTxt,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  IIf(
    [DescSesso]![Desc] = "Mista", [DescSesso_1]![Desc],
    [DescSesso]![Desc]
  ) AS DescSesso,
  Società.Società,
  MeetingAtleti.CodSocietà,
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  Distanze.Descrizione AS DescGara,
  MeetingIscritti.Assente,
  MeetingIscrizioni.EsitoGara,
  DescrizioneValidità.Sigla,
  Distanze.Staffetta,
  DescCategorie.Ordinamento,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  LocalitàTurni.DataI,
  MeetingIscrizioni.OreG,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  Format(
    Int([TempoGara] / 3600),
    "0"
  ) AS OreG1,
  Format(
    Int(
      ([tempogara] - [oreg1] * 3600) / 60
    ),
    "00"
  ) AS MinG1,
  Format(
    Int(
      [Tempogara] - [oreg1] * 3600 - [ming1] * 60
    ),
    "00"
  ) AS SecG1,
  Format(
    (
      [TempoGara] - Int([TempoGara])
    ) * 100,
    "00"
  ) AS CentG1,
  IIf(
    [MeetingIscrizioni]![EsitoGara] = 3,
    DescrizioneSqualifica([MeetingIscrizioni]![CodiceSqualifica], "", [MeetingIscrizioni]![NotaSqualifica]),
    IIf(
      [TempoGara] > 0,
      IIf(
        [TempoGara] >= 3600, [OreG1] & " " & [MinG1] & " " & [SecG1] & " " & [CentG1],
        [MinG1] & " " & [SecG1] & " " & [CentG1]
      ),
      [DescrizioneValidità]![Descrizione]
    )
  ) AS TempoGaraTxt,
  MeetingAtleti.AnnoNascita,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.Punteggio,
  IIf(
    [Località]![TipoPunteggio] = 1,
    IIf(
      [Punteggio] > 0,
      Format([Punteggio], "Fixed"),
      IIf(
        [PuntiTab] > 0,
        "(" & Format([PuntiTab], "Fixed")& ")",
        ""
      )
    ),
    Format([Punteggio], "Fixed")
  ) AS PunteggioTxt,
  MeetingIscrizioni.Punteggio2,
  IIf(
    [Punteggio2] > 0,
    Format([Punteggio2], "Fixed"),
    ""
  ) AS Punteggio2Txt,
  Mid$(
    [MeetingAtleti]![AnnoNascita], 3,
    2
  ) AS AnnoN,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzManuale,
  MeetingIscrizioni.PiazzAss,
  IIf(
    [MeetingIscrizioni]![GaraValida],
    IIf(
      [Piazzamento] <> 0,
      [Piazzamento] & ")",
      IIf(
        [MeetingIscrizioni]![EsitoGara] = 3,
        "sq", "nc"
      )
    ),
    "fc"
  ) AS PiazzamentoTxt,
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  MeetingIscrizioni.Min,
  MeetingIscrizioni.Sec,
  MeetingIscrizioni.Cent,
  LocalitàTurni.Periodo,
  LocalitàTurni.AperturaVasca,
  LocalitàTurni.InizioGare,
  DescrizioneValidità.Opzione,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  [Min] * 60 + [Sec] + [Cent] / 100 AS TempoIscrizione,
  IIf([min] = 0
  And [sec] = 0, 0, 1) AS TempoZero,
  IIf(
    [GareLocalità]![Sesso] = "z", [Distanze]![Descrizione],
    [Distanze]![Descrizione] & " " & [DescSesso]
  ) AS GaraTxtProgramma,
  IIf(
    [GareLocalità]![Sesso] = "z", [Distanze]![DescEng] & " - (" & [Distanze]![Descrizione] & ")",
    [Distanze]![DescEng] & " " & [DescSesso]![DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")"
  ) AS GaraTxtProgrammaEng,
  IIf(
    [GareLocalità]![idgara] Like "aus*",
    [Distanze]![Descrizione] & " " & [DescSesso],
    [Distanze]![Descrizione] & " " & [DescSesso] & " -- " & [DescCategorie]![DescCategoria]
  ) AS GaraTxtRisultati,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  MeetingIscrizioni.GaraAustraliana,
  MeetingIscritti.FuoriGara,
  MeetingIscrizioni.Registrazione,
  MeetingIscrizioni.SerieCrono AS Batteria,
  MeetingIscrizioni.ProgressivoCronologico,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.OrdinePartenza,
  [Batteria] & "/" & [Corsia] AS SerieCorsia,
  MeetingIscrizioni.GaraValida,
  LocalitàTurni.Titolo,
  GareLocalità.Id,
  MeetingIscrizioni.OrdineTempoIscrizione,
  GareLocalità.Stampato,
  MeetingIscrizioni.PuntiTab,
  IIf(
    [PuntiTab] > 0,
    CStr(
      Format([PuntiTab], "Fixed")
    ),
    ""
  ) AS PuntiTabTxt,
  GareLocalità.PunteggioTab,
  Regioni.Nazione,
  Società.Regione,
  MeetingIscrizioni.Primato,
  TipoPrimati.DescPrimato,
  TipoPrimati.SiglaPrimato,
  MeetingIscrizioni.PrimatoCat,
  IIf(
    [Primato] > 0
    And [Primato] < 10,
    [SiglaPrimato] & " (M" & [PrimatoCat] & ")",
    IIf(
      [Primato] > 9, [SiglaPrimato] & [GareLocalità]![IdVasca],
      ""
    )
  ) AS DescPrimatoTxt,
  MeetingIscrizioni.PrimatoPrec,
  MeetingAtleti.Veterano,
  MeetingIscrizioni.PiazzamentoVeterani,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    [Piazzamento], [MeetingIscrizioni!Tempogara]
  ) AS OrdineStampa,
  Località.TipoCampionato,
  MeetingIscrizioni.FlagPunti,
  Regioni.Europea,
  Località.TipoPunteggio,
  GareLocalità.FlagPunteggio,
  Regioni.Straniera,
  MeetingIscrizioni.IdRecord,
  MeetingIscrizioni.GaraAssente,
  MeetingIscrizioni.PiazzamentoRegione,
  MeetingAtleti.TipoAtleta,
  MeetingIscrizioni.EsitoGara,
  GareLocalità.TipoCrono,
  MeetingIscrizioni.PuntiValidiClSocietà,
  MeetingIscrizioni.PuntiValidiClSocietàPerformance,
  GareLocalità.Livello,
  MeetingIscrizioni.SqualificaDalNumPassaggio,
  MeetingIscrizioni.CodiceSqualifica,
  MeetingIscrizioni.NotaSqualifica,
  MeetingIscrizioni.OraGara,
  GareLocalità.TrasferimentoFin,
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.PuntiJolly
FROM
  Vasca
  INNER JOIN (
    (
      Società
      INNER JOIN Regioni ON Società.Regione = Regioni.Codice
    )
    INNER JOIN (
      (
        (
          DescCategorie
          INNER JOIN (
            Categorie
            INNER JOIN (
              MeetingAtleti
              INNER JOIN DescSesso AS DescSesso_1 ON MeetingAtleti.Sesso = DescSesso_1.Sesso
            ) ON (
              Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
            )
            AND (
              Categorie.Sesso = MeetingAtleti.Sesso
            )
            AND (
              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
            )
          ) ON DescCategorie.Categoria = Categorie.Categoria
        )
        INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
      )
      INNER JOIN (
        (
          Località
          INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
        )
        INNER JOIN (
          Distanze
          INNER JOIN (
            (
              DescSesso
              INNER JOIN GareLocalità ON DescSesso.Sesso = GareLocalità.Sesso
            )
            INNER JOIN (
              DescrizioneValidità
              INNER JOIN (
                MeetingIscrizioni
                LEFT JOIN TipoPrimati ON MeetingIscrizioni.Primato = TipoPrimati.IdPrimato
              ) ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
            ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
        AND (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
      ) ON (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
      AND (
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.ProgressivoCronologico,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.OrdineTempoIscrizione;
