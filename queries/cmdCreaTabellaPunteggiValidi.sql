SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  Count(MeetingIscrizioni.CodiceAtleta) AS NumPartecipanti,
  - Int(
    - [NumPartecipanti] * Max(
      [Località]![PercentualePunteggi]
    ) / 100
  ) AS LimitePosizione INTO LimiteClassificaPunteggiValidi
FROM
  MeetingIscritti
  INNER JOIN (
    (
      Località
      INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
    )
    INNER JOIN (
      (
        (
          MeetingIscrizioni
          INNER JOIN StampaRisultati ON MeetingIscrizioni.IdGaraLocalità = StampaRisultati.IdGaraLocalità
        )
        INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
      AND (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      AND (
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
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
      (MeetingIscrizioni.GaraValida) = True
    )
    AND (
      (MeetingIscritti.FuoriGara) = False
    )
    AND (
      (GareLocalità.FlagPunteggio) = True
    )
  )
GROUP BY
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.Sesso,
  Categorie.Categoria;
