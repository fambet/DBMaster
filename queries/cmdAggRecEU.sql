UPDATE
  (
    GareLocalità
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  MeetingIscrizioni.Primato = 2,
  MeetingIscrizioni.PrimatoPrec = [MeetingIscrizioni]![RecordEU]
WHERE
  (
    (
      (MeetingIscrizioni.Primato) = 0
    )
    AND (
      (MeetingIscrizioni.TempoGara) <= [MeetingIscrizioni]![RecordEU]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  );
