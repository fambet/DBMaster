SELECT DISTINCTROW
  Staffette.IdRecord,
  Staffette.CodSocietà AS CodiceAtleta,
  Staffette.CodSocietà AS CodiceAtleta_Stampa,
  Società.Società AS Atleta,
  GareLocalità.IdVasca,
  Staffette.CategoriaStaffetta AS Categoria,
  Staffette.CategoriaStaffetta AS CategoriaTxt,
  DescCategorie.DescCategoria,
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
    ""
  ) AS TempoGaraTxt,
  "" AS AnnoNascita,
  Staffette.TempoStaffetta AS TempoGara,
  Staffette.Punteggio,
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
  Staffette.EsitoGara AS Opzione,
  [Distanze]![Descrizione] & " " & [DescSesso]![Desc] & " -- " & [DescCategorie]![DescCategoria] & " (" & [DescCategorie]![DescCategoria2] & ")" AS GaraTxtRisultati,
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")" AS GaraTxtRisultatiEng,
  "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno] AS GaraTurno,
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
  Staffette.DescStaffettone AS RigaAtleti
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
                TipoPrimati
                INNER JOIN Staffette ON TipoPrimati.IdPrimato = Staffette.Primato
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
    )
    AND (
      (Staffette.Piazzamento) <= IIf(
        [Forms]![Inizio]![Premiazioni],
        [Forms]![Inizio]![NPremiazioni],
        10000
      )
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
