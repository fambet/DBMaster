INSERT INTO TempiRecordTemp (
  IdRecord, IdGaraLocalità, CodiceAtleta
)
SELECT
  MeetingIscrizioni.IdRecord,
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.CodiceAtleta
FROM
  GareLocalità
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN TempiRecord ON (
      MeetingIscrizioni.IdRecord = TempiRecord.IdRecord
    )
    AND (
      MeetingIscrizioni.IdLocalità = TempiRecord.IdLocalità
    )
  ) ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.TempoGara) <= TempiRecord!TempoRecord
    )
    And (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    And (
      (MeetingIscrizioni.Piazzamento) = 1
    )
    And (
      (MeetingIscrizioni.IdLocalità) = forms!ImpostaLocalitàMeeting!CercaLocalità
    )
  )
ORDER BY
  MeetingIscrizioni.TempoGara;
