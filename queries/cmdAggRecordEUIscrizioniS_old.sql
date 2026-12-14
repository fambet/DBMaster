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
    INNER JOIN TempiRecordEu ON (
      Categorie.Categoria = TempiRecordEu.IdCategoria
    )
    AND (
      MeetingAtleti.Sesso = TempiRecordEu.Sesso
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
