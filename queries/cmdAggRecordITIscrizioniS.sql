UPDATE
  (
    MeetingIscrizioni
    INNER JOIN (
      GareLocalità
      INNER JOIN TempiRecordIt ON (
        GareLocalità.IdVasca = TempiRecordIt.IdVasca
      )
      AND (
        GareLocalità.IdGara = TempiRecordIt.Gara
      )
    ) ON (
      MeetingIscrizioni.PrimatoCat = TempiRecordIt.IdCategoria
    )
    AND (
      GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
    )
  )
  INNER JOIN MeetingAtleti ON (
    MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  )
  AND (
    MeetingAtleti.Sesso = TempiRecordIt.Sesso
  )
SET
  MeetingIscrizioni.RecordIT = [TempiRecordIt]![TempoRecord]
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
