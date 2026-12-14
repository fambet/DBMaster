UPDATE
  Categorie
  INNER JOIN (
    StoricoGare
    INNER JOIN MeetingAtleti ON [StoricoGare].[CodiceAtleta] = [MeetingAtleti].[CodiceAtleta]
  ) ON [Categorie].[AnnoNascita] = [MeetingAtleti].[AnnoNascita]
SET
  StoricoGare.CategoriaGara = [Categorie]![Categoria]
WHERE
  (
    (
      ([StoricoGare].[CategoriaGara]) Is Null
    )
  );
