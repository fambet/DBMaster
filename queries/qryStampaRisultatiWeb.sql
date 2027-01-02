SELECT
  MeetingIscrizioni.IdRecord,
  "" AS DescRido,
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
      [MeetingIscrizioni]![EsitoGara] = 3,
      DescrizioneSqualifica([MeetingIscrizioni]![CodiceSqualifica], "", [MeetingIscrizioni]![NotaSqualifica]),
      IIf(
        [TempoGara] > 0,
        IIf(
          [TempoGara] >= 3600,
          Format([OreG], "00\.")& Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
          Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00")
        ),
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
    Format([Punteggio], "Fixed")
  ) AS PunteggioTxt,
  MeetingIscrizioni.Punteggio2,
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
      IIf(
        [MeetingIscrizioni]![CodiceSqualifica] = 0,
        "nc", "sq"
      )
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
  [Distanze]![Descrizione] & " " & [DescSesso] & " " & [GaraTurno] AS DescGara,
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
  MeetingIscrizioni.OnLine AS Esportabile,
  Distanze.Staffetta,
  Format([Atleta], ">") AS AtletaTxt
FROM
  Vasca
  INNER JOIN (
    Regioni
    INNER JOIN (
      (
        DescSesso
        INNER JOIN (
          DescCategorie
          INNER JOIN (
            Società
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
            ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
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
    ) ON Regioni.Codice = Società.CodRegSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
UNION
SELECT
  Staffette.IdRecord,
  Staffette.DescRido,
  Staffette.CodSocietà AS CodiceAtleta,
  Staffette.CodSocietà AS CodiceAtleta_Stampa,
  Società.Società AS Atleta,
  GareLocalità.IdVasca,
  Staffette.CategoriaStaffetta AS Categoria,
  [DescCategorie]![DescCategoria] AS CategoriaTxt,
  [DescCategorie]![DescCategoria] & " (" & [DescCategorie]![DescCategoria2] & ")" AS DescCategoria,
  IIf(
    [Staffette]![Sesso] = "Z", "X", [Staffette]![Sesso]
  ) AS Sesso,
  IIf(
    [Staffette]![Sesso] <> "z", [DescSesso]![Desc],
    ""
  ) AS DescSesso,
  [Società]![Società] & " - (" & [DescCategorie]![DescCategoria] & ")" AS Società,
  Staffette.IdGaraLocalità,
  GareLocalità.IdGara,
  Staffette.EsitoGara,
  DescCategorie.Ordinamento,
  LocalitàTurni.DataI,
  IIf(
    [Staffette]![EsitoGara] = 3,
    DescrizioneSqualifica([Staffette]![CodiceSqualifica], ""),
    IIf(
      [TempoStaffetta] > 0,
      Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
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
      Format([Punteggio], "Fixed")
    ),
    IIf(
      [Staffette]![EsitoGara] = 3, "", [DescrizioneValidità]![Sigla]
    )
  ) AS PunteggioTxt,
  Staffette.Punteggio2,
  Staffette.Piazzamento,
  IIf(
    [Piazzamento] <> 99,
    [Piazzamento],
    IIf(
      [valida],
      IIf(
        [Staffette]![CodiceSqualifica] = 0,
        "NC", "SQ"
      ),
      "FG"
    )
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
  )& " " & [DescSesso]![Desc] & [GaraTurno] AS DescGara,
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
  -1 AS Staffetta,
  "" AS AtletaTxt
FROM
  Regioni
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
                Società
                INNER JOIN (
                  (
                    DescrizioneValidità
                    INNER JOIN (
                      TipoPrimati
                      INNER JOIN Staffette ON TipoPrimati.IdPrimato = Staffette.Primato
                    ) ON DescrizioneValidità.Opzione = Staffette.EsitoGara
                  )
                  INNER JOIN Squalifiche ON Staffette.CodiceSqualifica = Squalifiche.CodiceSqualifica
                ) ON Società.CodSocietà = Staffette.CodSocietà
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
  ) ON Regioni.Codice = Società.CodRegSocietà
WHERE
  (
    (
      (Staffette.EsitoGara) <> 2
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
