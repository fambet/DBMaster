UPDATE
  (
    GareLocalità
    INNER JOIN TempiRecordIt ON (
      GareLocalità.IdVasca = TempiRecordIt.IdVasca
    )
    AND (
      GareLocalità.IdGara = TempiRecordIt.Gara
    )
    AND (
      MeetingIscrizioni.PrimatoCat = TempiRecordIt.IdCategoria
    )
    AND (
      MeetingAtleti.Sesso = TempiRecordIt.Sesso
    )
  )
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.RecordIT = [TempiRecordIt]![TempoRecord]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
