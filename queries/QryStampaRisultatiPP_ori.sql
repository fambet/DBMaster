SELECT
  MeetingIscrizioni.IdRecord,
  MeetingIscrizioni.CodiceAtleta,
  IIf(
    [Forms]![Inizio]![Comitato] = "FIN",
    [MeetingIscrizioni]![CodiceAtleta],
    ""
  ) AS CodiceAtleta_Stampa,
  MeetingAtleti.Atleta,
  Vasca.IdVasca,
  Vasca.Vasca,
  Categorie.Categoria,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    0, [Categorie]![Categoria]
  ) AS CategoriaTxt,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    "", [DescCategorie]![DescCategoria]
  ) AS DescCategoria,
  MeetingAtleti.Sesso,
  IIf(
    [DescSesso]![Sesso] <> "z", [Desc],
    ""
  ) AS DescSesso,
  Società.Società,
  MeetingAtleti.CodSocietà,
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  Distanze.Descrizione AS DescGara,
  MeetingIscritti.Assente,
  MeetingIscrizioni.EsitoGara,
  DescrizioneValidità.Sigla,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    0, [DescCategorie]![ordinamento]
  ) AS Ordinamento,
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
  IIf(
    [GareLocalità]![IdGara] <> "1500sl"
    And [GareLocalità]![Idgara] <> "800sl",
    Format(
      (
        [TempoGara] - Int([TempoGara])
      ) * 100,
      "00"
    ),
    Format(
      (
        [TempoGara] - Int([TempoGara])
      ) * 100,
      "00"
    )
  ) AS CentG1,
  IIf(
    Left([GareLocalità]![Idgara], 5) = "Austr",
    "",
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
  Mid$(
    [MeetingAtleti]![AnnoNascita], 3,
    2
  ) AS AnnoN,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzManuale,
  IIf(
    [MeetingIscrizioni]![GaraValida],
    IIf(
      [Piazzamento] <> 0,
      [Piazzamento] & IIf(
        [MeetingIscrizioni]![PiazzamentoRegione] > 0
        And [MeetingIscrizioni]![PiazzamentoRegione] < 4,
        IIf(
          [MeetingIscrizioni]![PiazzamentoRegione] <> [Piazzamento],
          "(" & [MeetingIscrizioni]![PiazzamentoRegione] & ")"
        )
      ),
      "nc"
    ),
    "fc"
  ) AS PiazzamentoTxt,
  Località.IdLocalità,
  [Località]![Descrizione] AS DescLocalità,
  Località.Località,
  DescrizioneValidità.Opzione,
  [Distanze]![Descrizione] & " " & [DescSesso] AS GaraTxtRisultati,
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")" AS GaraTxtRisultatiEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  MeetingIscrizioni.GaraAustraliana,
  MeetingIscritti.FuoriGara,
  MeetingIscrizioni.Registrazione,
  [MeetingIscrizioni]![SerieCrono] AS Batteria,
  MeetingIscrizioni.OrdinePartenza,
  [Batteria] & "/" & [Corsia] AS SerieCorsia,
  MeetingIscrizioni.GaraValida,
  GareLocalità.Id,
  Località.TipoCampionato,
  MeetingIscrizioni.OrdineTempoIscrizione,
  MeetingIscrizioni.PuntiTab,
  GareLocalità.PunteggioTab,
  IIf(
    [Regioni]![Nazione] = "ITA", [Regioni]![Codice],
    [Regioni]![Nazione]
  ) AS Regione,
  IIf([PuntiTab] > 0, [PuntiTab], "") AS PuntiTabTxt,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    [Piazzamento], [MeetingIscrizioni!Tempogara]
  ) AS OrdineStampa,
  MeetingIscrizioni.Primato,
  TipoPrimati.DescPrimato,
  TipoPrimati.SiglaPrimato,
  IIf(
    [Primato] > 0
    And [Primato] < 4, [SiglaPrimato] & " (M" & [PrimatoCat] & ")",
    [SiglaPrimato]
  ) AS DescPrimatoTxt,
  MeetingIscrizioni.PiazzamentoVeterani,
  MeetingAtleti.Veterano,
  [GareLocalità]![Turno] & Format([GareLocalità]![GaraNum], "00") AS OrdineGareRisultati,
  MeetingIscrizioni.PiazzamentoRegione,
  IIf(
    Left([GareLocalità]![Idgara], 5) = "Austr",
    True,
    False
  ) AS FlagAustraliana,
  IIf(
    [GareLocalità]![ClassificaPerAnno],
    [Categorie]![ClassificaPerAnno],
    0
  ) AS RaggruppamentoClassifica,
  IIf(
    [Categorie]![TipoAtleta] = "A",
    IIf(
      [GareLocalità]![ClassificaPerAnno],
      [Categorie]![DescClassificaPerAnno],
      ""
    ),
    ""
  ) AS DescClassificaPerAnno
FROM
  Vasca
  INNER JOIN (
    (
      Regioni
      INNER JOIN Società ON Regioni.Codice = Società.CodRegSocietà
    )
    INNER JOIN (
      (
        DescSesso
        INNER JOIN (
          DescCategorie
          INNER JOIN (
            Categorie
            INNER JOIN MeetingAtleti ON (
              Categorie.Sesso = MeetingAtleti.Sesso
            )
            AND (
              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
            )
            AND (
              Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
            )
          ) ON DescCategorie.Categoria = Categorie.Categoria
        ) ON DescSesso.Sesso = MeetingAtleti.Sesso
      )
      INNER JOIN (
        (
          Località
          INNER JOIN (
            Distanze
            INNER JOIN (
              MeetingIscritti
              INNER JOIN (
                DescrizioneValidità
                INNER JOIN (
                  (
                    StampaRisultati
                    INNER JOIN GareLocalità ON StampaRisultati.IdGaraLocalità = GareLocalità.Id
                  )
                  INNER JOIN (
                    MeetingIscrizioni
                    INNER JOIN TipoPrimati ON MeetingIscrizioni.Primato = TipoPrimati.IdPrimato
                  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
                ) ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
              ) ON (
                MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
              )
              AND (
                MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
              )
            ) ON Distanze.IdGara = GareLocalità.IdGara
          ) ON Località.IdLocalità = MeetingIscritti.IdLocalità
        )
        INNER JOIN LocalitàTurni ON (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
        AND (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
        AND (
          Località.IdLocalità = LocalitàTurni.IdLocalità
        )
      ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Società.CodRegSocietà) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![CodRegSocietà],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  );
