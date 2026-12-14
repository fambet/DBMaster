SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.Punteggio
FROM
  (
    (
      (
        MeetingIscrizioni
        INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
      AND (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      AND (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
    )
    INNER JOIN StampaRisultati ON MeetingIscrizioni.IdGaraLocalità = StampaRisultati.IdGaraLocalità
  )
  INNER JOIN GareLocalità ON MeetingIscrizioni.IdGaraLocalità = GareLocalità.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
