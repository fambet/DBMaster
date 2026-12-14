SELECT DISTINCT
  Categorie.Categoria
FROM
  (
    MeetingAtleti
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
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [LocalitàImp]
    )
  );
