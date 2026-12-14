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
UNION
SELECT
  Staffette.CodSocietà AS CodiceAtleta,
  Società.Società AS Atleta,
  DescCategorie.DescCategoria,
  Staffette.Sesso,
  Società.Società,
  GareLocalità.IdGara,
  GareLocalità.GaraNum,
  Staffette.EsitoGara,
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
  "" AS AnnoNascita,
  Staffette.TempoStaffetta AS TempoGara,
  Format([staffette]![PuntiTab], "Fixed") AS PunteggioTxt,
  Staffette.PiazzAss,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  [Distanze]![Descrizione] & " " & [DescSesso]![Desc] AS GaraTxtRisultati,
  "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno] AS GaraTurno,
  Società.Regione,
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso]![Desc] & ")" AS GaraTxtRisultatiEng
FROM
  Società
  INNER JOIN (
    DescCategorie
    INNER JOIN (
      DescSesso
      INNER JOIN (
        (
          (
            Località
            INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
          )
          INNER JOIN (
            Distanze
            INNER JOIN (
              StampaRisultati
              INNER JOIN GareLocalità ON StampaRisultati.IdGaraLocalità = GareLocalità.Id
            ) ON Distanze.IdGara = GareLocalità.IdGara
          ) ON (
            LocalitàTurni.Turno = GareLocalità.Turno
          )
          AND (
            LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
          )
        )
        INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
      ) ON DescSesso.Sesso = Staffette.Sesso
    ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Staffette.EsitoGara) <> 2
    )
    AND (
      (Staffette.PiazzAss) <= [forms]![StampaRisultati]![NumAtleti]
      And (Staffette.PiazzAss) > 0
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
