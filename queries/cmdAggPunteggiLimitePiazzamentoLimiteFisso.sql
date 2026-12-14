UPDATE
  StampaRisultati
  INNER JOIN (
    (
      Località
      INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
    )
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON StampaRisultati.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Punteggio = 0
WHERE
  (
    (
      (MeetingIscrizioni.Piazzamento) > [Località]![LimiteGareClMSocieta]
    )
  );
