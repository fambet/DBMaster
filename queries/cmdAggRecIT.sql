UPDATE
  (
    GareLocalità
    INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
  )
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Primato = 1,
  MeetingIscrizioni.PrimatoPrec = [MeetingIscrizioni]![RecordIT]
WHERE
  (
    (
      (MeetingIscrizioni.Primato) = 0
    )
    AND (
      (MeetingIscrizioni.TempoGara) <= [MeetingIscrizioni]![RecordIT]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  );
