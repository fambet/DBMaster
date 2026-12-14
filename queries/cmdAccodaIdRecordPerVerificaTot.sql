INSERT INTO IdRecordManifestazioneVerifica (IdRecord, Registrazione)
SELECT
  TempiRecord.IdRecord,
  MeetingIscrizioni.Registrazione
FROM
  GareLocalità
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN TempiRecord ON MeetingIscrizioni.IdRecord = TempiRecord.IdRecord
  ) ON (
    GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  AND (
    GareLocalità.IdLocalità = TempiRecord.IdLocalità
  )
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
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  MeetingIscrizioni.TempoGara;
