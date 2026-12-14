UPDATE
  (
    GareLocalità
    INNER JOIN TempiRecordMondiali ON (
      GareLocalità.IdVasca = TempiRecordMondiali.IdVasca
    )
    AND (
      GareLocalità.IdGara = TempiRecordMondiali.Gara
    )
    AND (
      MeetingIscrizioni.PrimatoCat = TempiRecordMondiali.IdCategoria
    )
    AND (
      MeetingAtleti.Sesso = TempiRecordMondiali.Sesso
    )
  )
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.RecordMO = [TempiRecordMondiali]![TempoRecord]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
