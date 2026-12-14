UPDATE
  GareLocalità
  INNER JOIN (
    (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    )
    INNER JOIN TempiRecordEu ON (
      MeetingAtleti.Sesso = TempiRecordEu.Sesso
    )
    AND (
      MeetingIscrizioni.PrimatoCat = TempiRecordEu.IdCategoria
    )
  ) ON (
    GareLocalità.IdVasca = TempiRecordEu.IdVasca
  )
  AND (
    GareLocalità.IdGara = TempiRecordEu.Gara
  )
  AND (
    GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
SET
  MeetingIscrizioni.RecordEU = [TempiRecordEu]![TempoRecord]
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
      (GareLocalità.IdGara) Like [GaraImp]
    )
  );
