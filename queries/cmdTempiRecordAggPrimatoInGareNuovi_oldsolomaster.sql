UPDATE
  GareLocalità
  INNER JOIN (
    Categorie
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Primato = 4,
  MeetingIscrizioni.PrimatoCat = [Categorie]![Categoria]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.IdRecord) Is Null
      Or (MeetingIscrizioni.IdRecord) = 0
    )
    AND (
      (MeetingIscrizioni.Piazzamento) = 1
    )
    AND (
      (MeetingIscrizioni.GaraValida) = True
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "M"
    )
  );
