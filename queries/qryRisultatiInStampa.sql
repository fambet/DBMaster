SELECT
  GareLocalità.IdGaraLocalità
FROM
  MeetingIscritti
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      (
        StampaRisultati
        INNER JOIN GareLocalità ON StampaRisultati.IdGaraLocalità = GareLocalità.Id
      )
      INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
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
  );
UNION
SELECT
  Staffette.IdGaraLocalità
FROM
  (
    Località
    INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
  )
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
    )
    INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON (
    LocalitàTurni.Turno = GareLocalità.Turno
  )
  AND (
    LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
  )
WHERE
  (
    (
      (Staffette.EsitoGara) <> 2
    )
  );
