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
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      DescCategorie
      INNER JOIN (
        Distanze
        INNER JOIN (
          DescSesso
          INNER JOIN (
            (
              StampaRisultati
              INNER JOIN GareLocalità ON StampaRisultati.IdGaraLocalità = GareLocalità.Id
            )
            INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
          ) ON DescSesso.Sesso = Staffette.Sesso
        ) ON Distanze.IdGara = GareLocalità.IdGara
      ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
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
