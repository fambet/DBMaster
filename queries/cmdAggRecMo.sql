UPDATE
  (
    GareLocalità
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  MeetingIscrizioni.Primato = 3,
  MeetingIscrizioni.PrimatoPrec = MeetingIscrizioni!RecordMO
WHERE
  (
    (
      (MeetingIscrizioni.Primato) = 0
    )
    AND (
      (MeetingIscrizioni.TempoGara) <= [MeetingIscrizioni]![RecordMO]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  );
