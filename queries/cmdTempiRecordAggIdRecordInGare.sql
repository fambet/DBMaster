UPDATE
  (
    (
      GareLocalità
      INNER JOIN TempiRecord ON GareLocalità.IdGara = TempiRecord.Gara
    )
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON (
      TempiRecord.IdLocalità = MeetingIscrizioni.IdLocalità
    )
    AND (
      GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
    )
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
  AND (
    TempiRecord.Cat = Categorie.Categoria
  )
  AND (
    Categorie.Sesso = TempiRecord.Sesso
  )
SET
  MeetingIscrizioni.IdRecord = TempiRecord!IdRecord
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
