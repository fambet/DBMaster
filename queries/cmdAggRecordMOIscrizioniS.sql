UPDATE
  GareLocalità
  INNER JOIN (
    (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    )
    INNER JOIN TempiRecordMondiali ON (
      MeetingAtleti.Sesso = TempiRecordMondiali.Sesso
    )
    AND (
      MeetingIscrizioni.PrimatoCat = TempiRecordMondiali.IdCategoria
    )
  ) ON (
    GareLocalità.IdVasca = TempiRecordMondiali.IdVasca
  )
  AND (
    GareLocalità.IdGara = TempiRecordMondiali.Gara
  )
  AND (
    GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
SET
  MeetingIscrizioni.RecordMO = [TempiRecordMondiali]![TempoRecord]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = IIf(
        [LocalitaImp] > 0, [LocalitaImp], [GareLocalità!IdLocalità]
      )
    )
    AND (
      (MeetingIscrizioni.CodiceAtleta) = [CodAtletaImp]
    )
    AND (
      (GareLocalità.IdGara) Like [garaImp]
    )
  );
