SELECT
  MeetingIscritti.CodiceAtleta
FROM
  (
    Categorie
    INNER JOIN MeetingAtleti ON (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
    AND (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
  )
  INNER JOIN (
    MeetingIscritti
    INNER JOIN MeetingIscrizioni ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.Punteggio) > 0
    )
  )
GROUP BY
  MeetingIscritti.CodiceAtleta;
