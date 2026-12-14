INSERT INTO IdRecordManifestazioneVerifica (IdRecord, Registrazione)
SELECT
  TempiRecord.IdRecord,
  MeetingIscrizioni.Registrazione
FROM
  (
    MeetingIscrizioni
    INNER JOIN TempiRecord ON MeetingIscrizioni.IdRecord = TempiRecord.IdRecord
  )
  INNER JOIN StampaRisultati ON MeetingIscrizioni.IdGaraLocalità = StampaRisultati.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingIscrizioni.Piazzamento) = 1
    )
    AND (
      (MeetingIscrizioni.GaraValida) = True
    )
  )
ORDER BY
  MeetingIscrizioni.TempoGara;
