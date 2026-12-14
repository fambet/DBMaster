SELECT
  Località.TipoCampionato,
  Località.IdLocalità,
  Località.DataManifestazione,
  Società.CodSocietà,
  Format(
    MeetingIscrizioni.Punteggio, "#.00"
  ) AS Punteggio,
  IIf(
    [MeetingIscrizioni].[Piazzamento] = 1,
    1, 0
  ) AS Oro,
  IIf(
    [MeetingIscrizioni].[Piazzamento] = 2,
    1, 0
  ) AS Argento,
  IIf(
    [MeetingIscrizioni].[Piazzamento] = 3,
    1, 0
  ) AS Bronzo,
  Format(
    [MeetingIscrizioni].[Punteggio],
    "#.00"
  ) AS PunteggioGare
FROM
  Società
  INNER JOIN (
    (
      Località
      INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
    )
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  MeetingIscrizioni.EsitoGara = 1
  AND MeetingAtleti.TipoAtleta = "m"
  AND MeetingIscrizioni.PuntiValidiClSocietà = True;
UNION ALL
SELECT
  Località.TipoCampionato,
  Località.IdLocalità,
  Località.DataManifestazione,
  Società.CodSocietà,
  Format(Staffette.Punteggio, "#.00") AS Punteggio,
  IIf(Staffette.Piazzamento = 1, 1, 0) AS Oro,
  IIf(Staffette.Piazzamento = 2, 1, 0) AS Argento,
  IIf(Staffette.Piazzamento = 3, 1, 0) AS Bronzo,
  0 AS PunteggioGare
FROM
  DescCategorie
  INNER JOIN (
    Società
    INNER JOIN (
      (
        (
          TipoCampionato
          INNER JOIN Località ON TipoCampionato.TipoCampionato = Località.TipoCampionato
        )
        INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
      )
      INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
    ) ON Società.CodSocietà = Staffette.CodSocietà
  ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
WHERE
  (
    (
      (Staffette.EsitoGara) = 1
    )
    AND (
      (DescCategorie.TipoAtleta) = "m"
    )
  );
UNION ALL
SELECT
  Località.TipoCampionato,
  Località.IdLocalità,
  Località.DataManifestazione,
  MeetingAtleti.CodSocietà,
  Format(
    Combinata.PunteggioCombinata, "#.00"
  ) AS Punteggio,
  IIf(
    [Combinata].[ClCombinata] = 1, 1, 0
  ) AS Oro,
  IIf(
    [Combinata].[ClCombinata] = 2, 1, 0
  ) AS Argento,
  IIf(
    [Combinata].[ClCombinata] = 3, 1, 0
  ) AS Bronzo,
  Format(
    Combinata.PunteggioCombinata, "#.00"
  ) AS PunteggioGare
FROM
  MeetingAtleti
  INNER JOIN (
    Località
    INNER JOIN Combinata ON Località.IdLocalità = Combinata.IdLocalità
  ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
WHERE
  Combinata.PunteggioCombinata > 0
  AND MeetingAtleti.TipoAtleta = "m";
