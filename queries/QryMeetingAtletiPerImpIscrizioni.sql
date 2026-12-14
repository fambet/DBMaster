SELECT
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.IdAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.AnnoNascita,
  Categorie.Categoria
FROM
  MeetingAtleti
  INNER JOIN Categorie ON (
    MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
  )
  AND (
    Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
  )
  AND (
    Categorie.Sesso = MeetingAtleti.Sesso
  );
