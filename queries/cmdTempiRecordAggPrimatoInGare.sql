UPDATE
  Categorie
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN (
        MeetingIscrizioni
        INNER JOIN TempiRecord ON (
          MeetingIscrizioni.IdRecord = TempiRecord.Idrecord
        )
        AND (
          MeetingIscrizioni.IdLocalità = TempiRecord.IdLocalità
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
SET
  MeetingIscrizioni.Primato = 4,
  MeetingIscrizioni.PrimatoCat = [Categorie]![Categoria],
  MeetingIscrizioni.PrimatoPrec = [TempiRecord]![TempoRecord]
WHERE
  (
    (
      (MeetingIscrizioni.TempoGara) <= [TempiRecord]![TempoRecord]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingIscrizioni.Piazzamento) = 1
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraValida) = True
    )
  );
