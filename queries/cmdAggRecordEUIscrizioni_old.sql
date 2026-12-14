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
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
      AND (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
    )
    INNER JOIN TempiRecordEu ON (
      Categorie.Categoria = TempiRecordEu.IdCategoria
    )
    AND (
      Categorie.Sesso = TempiRecordEu.Sesso
    )
  ) ON (
    GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  AND (
    GareLocalità.IdVasca = TempiRecordEu.IdVasca
  )
  AND (
    GareLocalità.IdGara = TempiRecordEu.Gara
  )
SET
  MeetingIscrizioni.RecordEU = [TempiRecordEu]![TempoRecord]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
