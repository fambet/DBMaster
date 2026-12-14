SELECT
  Categorie.TipoAtleta,
  Categorie.Sesso,
  Categorie.AnnoNascita,
  Categorie.Categoria,
  Categorie.Età,
  Categorie.ClassificaPerAnno,
  Categorie.DescClassificaPerAnno
FROM
  Categorie
ORDER BY
  Categorie.TipoAtleta,
  Categorie.Sesso,
  Categorie.AnnoNascita DESC,
  Categorie.Età;
