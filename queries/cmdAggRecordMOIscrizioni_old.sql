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
    INNER JOIN TempiRecordMondiali ON (
      Categorie.Categoria = TempiRecordMondiali.IdCategoria
    )
    AND (
      Categorie.Sesso = TempiRecordMondiali.Sesso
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
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
