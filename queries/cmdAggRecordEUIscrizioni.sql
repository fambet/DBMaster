UPDATE
  (
    GareLocalità
    INNER JOIN TempiRecordEu ON (
      GareLocalità.IdVasca = TempiRecordEu.IdVasca
    )
    AND (
      GareLocalità.IdGara = TempiRecordEu.Gara
    )
    AND (
      MeetingIscrizioni.PrimatoCat = TempiRecordEu.IdCategoria
    )
    AND (
      MeetingAtleti.Sesso = TempiRecordEu.Sesso
    )
  )
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.RecordEU = [TempiRecordEu]![TempoRecord]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
