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
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  MeetingIscrizioni.EsitoGara,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    0, [DescCategorie]![ordinamento]
  ) AS Ordinamento,
  LocalitàTurni.DataI,
  IIf(
    Left([GareLocalità]![Idgara], 5) = "Austr",
    "",
    IIf(
      [TempoGara] > 0,
      IIf(
        [TempoGara] >= 3600,
        Format([OreG], "00\.")& Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
        Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00")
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
  DescrizioneValidità.Opzione,
  [Distanze]![Descrizione] & " " & [DescSesso] AS GaraTxtRisultati,
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")" AS GaraTxtRisultatiEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  MeetingIscrizioni.GaraAustraliana,
  MeetingIscrizioni.GaraValida,
  GareLocalità.Id,
  MeetingIscrizioni.PuntiTab,
  IIf([PuntiTab] > 0, [PuntiTab], "") AS PuntiTabTxt,
  IIf(
    [Regioni]![Nazione] = "ITA", [Regioni]![Codice],
    [Regioni]![Nazione]
  ) AS Regione,
  MeetingIscrizioni.Primato,
  TipoPrimati.SiglaPrimato,
  IIf(
    [Primato] > 0
    And [Primato] < 4, [SiglaPrimato] & " (M" & [PrimatoCat] & ")",
    [SiglaPrimato]
  ) AS DescPrimatoTxt,
  [GareLocalità]![Turno] & Format([GareLocalità]![GaraNum], "00") AS OrdineGareRisultati,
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
  ) AS DescClassificaPerAnno,
  "" AS RigaAtleti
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
              Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
            )
            AND (
              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
            )
            AND (
              Categorie.Sesso = MeetingAtleti.Sesso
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
