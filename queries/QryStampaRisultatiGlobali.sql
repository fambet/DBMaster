SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  [Atleta] & IIf(
    [Località]![ClassificaVeterani]
    And [MeetingAtleti]![Veterano],
    " --  UNVS", ""
  ) AS Atleta2,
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
  Distanze.Descrizione AS DescGara,
  DescCategorie.Ordinamento,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.IdGara,
  MeetingIscrizioni.EsitoGara,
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
  MeetingIscrizioni.TempoGara,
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
  IIf(
    [Punteggio] > 0,
    Format([Punteggio], "Fixed"),
    ""
  ) AS PunteggioTxt,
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
      [Piazzamento] <> 0, [Piazzamento] & ")",
      "nc"
    ),
    "fg"
  ) AS PiazzamentoTxt,
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  LocalitàTurni.Periodo,
  IIf(
    [GareLocalità]![idgara] Like "aus*",
    [Distanze]![Descrizione] & " " & [DescSesso],
    [Distanze]![Descrizione] & " " & [DescSesso] & " -- " & [DescCategorie]![DescCategoria]
  ) AS GaraTxtRisultati,
  IIf(
    [GareLocalità]![idgara] Like "aus*",
    [Distanze]![Descrizione], [Distanze]![Descrizione]
  ) AS GaraTxtRisultatiSingolaSocieta,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  MeetingIscrizioni.GaraAustraliana,
  LocalitàTurni.Titolo,
  IIf(
    [PuntiTab] > 0,
    CStr(
      Format([PuntiTab], "0000.00")
    ),
    ""
  ) AS PuntiTabTxt,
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
  MeetingAtleti.Veterano,
  MeetingIscrizioni.PiazzamentoVeterani,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    [Piazzamento], [MeetingIscrizioni!Tempogara]
  ) AS OrdineStampa,
  Regioni.Straniera,
  MeetingIscrizioni.IdRecord
FROM
  Vasca
  INNER JOIN (
    (
      DescCategorie
      INNER JOIN (
        (
          Società
          INNER JOIN Regioni ON Società.Regione = Regioni.Codice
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
          INNER JOIN DescSesso AS DescSesso_1 ON MeetingAtleti.Sesso = DescSesso_1.Sesso
        ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
      ) ON DescCategorie.Categoria = Categorie.Categoria
    )
    INNER JOIN (
      (
        Località
        INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
      )
      INNER JOIN (
        Distanze
        INNER JOIN (
          MeetingIscritti
          INNER JOIN (
            (
              DescSesso
              INNER JOIN GareLocalità ON DescSesso.Sesso = GareLocalità.Sesso
            )
            INNER JOIN (
              DescrizioneValidità
              INNER JOIN (
                TipoPrimati
                INNER JOIN MeetingIscrizioni ON TipoPrimati.IdPrimato = MeetingIscrizioni.Primato
              ) ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
            ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON (
            MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
          )
          AND (
            MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
          )
        ) ON Distanze.IdGara = GareLocalità.IdGara
      ) ON (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
      AND (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
    ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = IIf(
        [Forms]![StampaRiepilogoRisultati]![Società] = 0,
        [Società]![Società], [Forms]![StampaRiepilogoRisultati]![Società]
      )
    )
    AND (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum;
