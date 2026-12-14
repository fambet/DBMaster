UPDATE
  GareLocalità
  INNER JOIN (
    (
      (
        MeetingIscrizioni
        INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
    )
    INNER JOIN TempiRecordIt ON (
      Categorie.Categoria = TempiRecordIt.IdCategoria
    )
    AND (
      MeetingAtleti.Sesso = TempiRecordIt.Sesso
    )
  ) ON (
    GareLocalità.IdVasca = TempiRecordIt.IdVasca
  )
  AND (
    GareLocalità.IdGara = TempiRecordIt.Gara
  )
  AND (
    GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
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
