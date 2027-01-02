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
      IIf(
        [MeetingIscrizioni]![EsitoGara] = 3,
        DescrizioneSqualifica([MeetingIscrizioni]![CodiceSqualifica], "", [MeetingIscrizioni]![NotaSqualifica]),
        [DescrizioneValidità]![Descrizione]
      )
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
    Format([Punteggio], "Fixed")& IIf(
      [MeetingIscrizioni]![PuntiJolly] = -1,
      IIf(
        [Località]![CoefficienteJolly] > 1,
        "J", ""
      ),
      ""
    )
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
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")" & "Event " & " " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno] AS GaraTxtRisultatiEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  [Distanze]![Descrizione] & " " & [DescSesso] & " " & [GaraTurno] AS GaraTxtRisultati,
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
  "" AS RigaAtleti,
  MeetingIscrizioni.Registrazione,
  IIf(
    [MeetingIscrizioni]![EsitoGara] = 3,
    DescrizioneSqualifica([MeetingIscrizioni]![CodiceSqualifica], "", [MeetingIscrizioni]![NotaSqualifica]), ""
  ) AS DescSqualifica,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscritti.OnLine AS Esportabile,
  Distanze.Staffetta,
  Format([Atleta], ">") AS AtletaTxt,
  MeetingIscrizioni.OnLine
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
          (
            Località
            INNER JOIN MeetingIscritti ON Località.IdLocalità = MeetingIscritti.IdLocalità
          )
          INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
        )
        INNER JOIN (
          Distanze
          INNER JOIN (
            (
              StampaRisultati
              INNER JOIN GareLocalità ON StampaRisultati.IdGaraLocalità = GareLocalità.Id
            )
            INNER JOIN (
              (
                DescrizioneValidità
                INNER JOIN (
                  MeetingIscrizioni
                  INNER JOIN TipoPrimati ON MeetingIscrizioni.Primato = TipoPrimati.IdPrimato
                ) ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
              )
              INNER JOIN Squalifiche ON MeetingIscrizioni.CodiceSqualifica = Squalifiche.CodiceSqualifica
            ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON (
          MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
        )
        AND (
          MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
        AND (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
        AND (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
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
UNION
SELECT
  Staffette.IdRecord,
  Staffette.CodSocietà AS CodiceAtleta,
  Staffette.CodSocietà AS CodiceAtleta_Stampa,
  Società.Società AS Atleta,
  GareLocalità.IdVasca,
  Staffette.CategoriaStaffetta AS Categoria,
  [DescCategorie]![DescCategoria] AS CategoriaTxt,
  [DescCategorie]![DescCategoria] & " (" & [DescCategorie]![DescCategoria2] & ")" AS DescCategoria,
  Staffette.Sesso,
  IIf(
    [Staffette]![Sesso] <> "z", [DescSesso]![Desc],
    ""
  ) AS DescSesso,
  "" AS Società,
  Staffette.IdGaraLocalità,
  GareLocalità.IdGara,
  Staffette.EsitoGara,
  DescCategorie.Ordinamento,
  LocalitàTurni.DataI,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
    IIf(
      [Staffette]![EsitoGara] = 3,
      DescrizioneSqualifica([Staffette]![CodiceSqualifica], ""),
      ""
    )
  ) AS TempoGaraTxt,
  "" AS AnnoNascita,
  Staffette.TempoStaffetta AS TempoGara,
  Staffette.Punteggio,
  IIf(
    [TempoStaffetta] > 0,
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
      Format([Punteggio], "Fixed")& IIf(
        [Staffette]![PuntiJolly] = -1,
        IIf(
          [Località]![CoefficienteJolly] > 1,
          "J", ""
        ),
        ""
      )
    ),
    IIf(
      [Staffette]![EsitoGara] = 3, "", [DescrizioneValidità]![Sigla]
    )
  ) AS PunteggioTxt,
  Staffette.Punteggio2,
  "" AS AnnoN,
  Staffette.Piazzamento,
  IIf(
    [Piazzamento] <> 99,
    [Piazzamento] & ")",
    IIf([valida], "NC", "FG")
  ) AS PiazzamentoTxt,
  GareLocalità.IdLocalità,
  Località.Descrizione AS DescLocalità,
  DescrizioneValidità.Opzione,
  [Distanze]![DescEng] & " " & [DescSessoEng] AS GaraTxtRisultatiEng,
  "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno] AS GaraTurno,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  )& " " & [DescSesso]![Desc] & [GaraTurno] AS GaraTxtRisultati,
  "" AS GaraAustraliana,
  Staffette.Valida AS GaraValida,
  GareLocalità.Id,
  Staffette.PuntiTab,
  IIf([PuntiTab] > 0, [PuntiTab], "") AS PuntiTabTxt,
  IIf(
    [Regioni]![Nazione] = "ITA", [Regioni]![Codice],
    [Regioni]![Nazione]
  ) AS Regione,
  Staffette.Primato,
  TipoPrimati.SiglaPrimato,
  TipoPrimati.SiglaPrimato AS DescPrimatoTxt,
  [GareLocalità]![Turno] & Format([GareLocalità]![GaraNum], "00") AS OrdineGareRisultati,
  1 AS RaggruppamentoClassifica,
  Null AS DescClassificaPerAnno,
  Staffette.DescStaffettone AS RigaAtleti,
  Staffette.Registrazione,
  IIf(
    [Staffette]![EsitoGara] = 3, [Squalifiche]![Squalifica],
    ""
  ) AS DescSqualifica,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  Staffette.Esportabile,
  Distanze.Staffetta,
  "" AS AtletaTxt,
  Staffette.OnLine
FROM
  (
    Regioni
    INNER JOIN Società ON Regioni.Codice = Società.CodRegSocietà
  )
  INNER JOIN (
    (
      Località
      INNER JOIN (
        DescCategorie
        INNER JOIN (
          Distanze
          INNER JOIN (
            DescSesso
            INNER JOIN (
              (
                GareLocalità
                INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
              )
              INNER JOIN (
                (
                  DescrizioneValidità
                  INNER JOIN (
                    TipoPrimati
                    INNER JOIN Staffette ON TipoPrimati.IdPrimato = Staffette.Primato
                  ) ON DescrizioneValidità.Opzione = Staffette.EsitoGara
                )
                INNER JOIN Squalifiche ON Staffette.CodiceSqualifica = Squalifiche.CodiceSqualifica
              ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
            ) ON DescSesso.Sesso = Staffette.Sesso
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
      ) ON Località.IdLocalità = GareLocalità.IdLocalità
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
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Staffette.EsitoGara) <> 2
      And (Staffette.EsitoGara) <> 2
    )
    AND (
      (Staffette.Piazzamento) <= 10000
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (
        IIf(
          [Regioni]![Nazione] = "ITA", [Regioni]![Codice],
          [Regioni]![Nazione]
        )
      ) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  );
