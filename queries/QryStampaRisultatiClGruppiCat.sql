SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  Vasca.IdVasca,
  Vasca.Vasca,
  Categorie.Categoria,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    0, [GruppiCategoriaLocalità]![DescGruppo]
  ) AS CategoriaTxt,
  GruppiCategoriaLocalità.DescGruppo AS DescCategoria,
  MeetingAtleti.Sesso,
  DescSesso.Desc AS DescSesso,
  Società.Società,
  MeetingAtleti.CodSocietà,
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  Distanze.Descrizione AS DescGara,
  MeetingIscritti.Assente,
  MeetingIscrizioni.EsitoGara,
  DescrizioneValidità.Sigla,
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
    [Punteggio] > 0,
    Format([Punteggio], "Fixed"),
    ""
  ) AS PunteggioTxt,
  Mid$(
    [MeetingAtleti]![AnnoNascita], 3,
    2
  ) AS AnnoN,
  MeetingIscrizioni.PiazzGruppoCat AS Piazzamento,
  MeetingIscrizioni.PiazzManuale,
  IIf(
    [MeetingIscrizioni]![GaraValida],
    IIf(
      [PiazzGruppoCat] <> 0, [PiazzGruppoCat] & ")",
      "nc"
    ),
    "fg"
  ) AS PiazzamentoTxt,
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  DescrizioneValidità.Opzione,
  [Distanze]![Descrizione] & " " & [DescSesso] AS GaraTxtRisultati,
  "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno] AS GaraTurno,
  MeetingIscrizioni.GaraAustraliana,
  MeetingIscritti.FuoriGara,
  MeetingIscrizioni.Registrazione,
  MeetingIscrizioni.OrdinePartenza,
  MeetingIscrizioni.GaraValida,
  GareLocalità.Id,
  Località.TipoCampionato,
  MeetingIscrizioni.OrdineTempoIscrizione,
  MeetingIscrizioni.PuntiTab,
  GareLocalità.PunteggioTab,
  Società.Regione,
  IIf([PuntiTab] > 0, [PuntiTab], "") AS PuntiTabTxt,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    [Piazzamento], [MeetingIscrizioni!Tempogara]
  ) AS OrdineStampa,
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")" AS GaraTxtRisultatiEng
FROM
  Vasca
  INNER JOIN (
    (
      (
        Località
        INNER JOIN (
          DescSesso
          INNER JOIN (
            DescCategorie
            INNER JOIN (
              (
                Società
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
                ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
              )
              INNER JOIN GruppiCategoriaLocalità ON MeetingAtleti.GruppoCategoria = GruppiCategoriaLocalità.GruppoCategoria
            ) ON DescCategorie.Categoria = Categorie.Categoria
          ) ON DescSesso.Sesso = MeetingAtleti.Sesso
        ) ON Località.IdLocalità = GruppiCategoriaLocalità.IdLocalità
      )
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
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
            DescrizioneValidità
            INNER JOIN MeetingIscrizioni ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
          ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
        ) ON (
          MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
        AND (
          MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
        )
        AND (
          MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
        )
      ) ON Distanze.IdGara = GareLocalità.IdGara
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (
        MeetingIscrizioni.PiazzGruppoCat
      ) <= [forms]![StampaRisultati]![NumAtletiGruppiCat]
      And (
        MeetingIscrizioni.PiazzGruppoCat
      ) > 0
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
