UPDATE
  (
    Categorie
    INNER JOIN (
      (
        GareLocalità
        INNER JOIN (
          TempiRecordTemp
          INNER JOIN MeetingIscrizioni ON (
            TempiRecordTemp.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
          )
          AND (
            TempiRecordTemp.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          )
        ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      )
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
    AND (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
  )
  INNER JOIN TempiRecord ON TempiRecordTemp.IdRecord = TempiRecord.Idrecord
SET
  MeetingIscrizioni.Primato = 4,
  MeetingIscrizioni.PrimatoCat = [Categorie]![Categoria],
  MeetingIscrizioni.PrimatoPrec = [TempiRecord]![TempoRecord]
WHERE
  (
    (
      (MeetingIscrizioni.GaraValida) = True
    )
  );
