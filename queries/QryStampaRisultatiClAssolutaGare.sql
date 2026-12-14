SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  Società.Società,
  GareLocalità.IdGara,
  GareLocalità.GaraNum,
  MeetingIscrizioni.EsitoGara,
  GareLocalità.Turno,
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
    [TempoGara] >= 3600, [OreG1] & " " & [MinG1] & " " & [SecG1] & " " & [CentG1],
    [MinG1] & " " & [SecG1] & " " & [CentG1]
  ) AS TempoGaraTxt,
  MeetingAtleti.AnnoNascita,
  MeetingIscrizioni.TempoGara,
  Format(
    [MeetingIscrizioni]![PuntiTab],
    "Fixed"
  ) AS PunteggioTxt,
  MeetingIscrizioni.PiazzAss,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  [Distanze]![Descrizione] & " " & [DescSesso]![Desc] AS GaraTxtRisultati,
  "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno] AS GaraTurno,
  Società.Regione,
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso]![Desc] & ")" AS GaraTxtRisultatiEng
FROM
  (
    (
      DescSesso
      INNER JOIN (
        DescCategorie
        INNER JOIN (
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
        ) ON DescCategorie.Categoria = Categorie.Categoria
      ) ON DescSesso.Sesso = MeetingAtleti.Sesso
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
          StampaRisultati
          INNER JOIN GareLocalità ON StampaRisultati.IdGaraLocalità = GareLocalità.Id
        )
        INNER JOIN (
          DescrizioneValidità
          INNER JOIN MeetingIscrizioni ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
        ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      ) ON Distanze.IdGara = GareLocalità.IdGara
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ) ON (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (MeetingIscrizioni.PiazzAss) <= [forms]![StampaRisultati]![NumAtleti]
      And (MeetingIscrizioni.PiazzAss) > 0
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
