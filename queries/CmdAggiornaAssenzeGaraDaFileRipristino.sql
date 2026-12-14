UPDATE
  GareLocalità
  INNER JOIN (
    RegGareAssenti
    INNER JOIN MeetingIscrizioni ON (
      RegGareAssenti.Registrazione = MeetingIscrizioni.Registrazione
    )
    AND (
      RegGareAssenti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.GaraAssente = False
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 2
    )
  );
