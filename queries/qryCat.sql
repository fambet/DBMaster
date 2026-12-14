SELECT
  Categorie.AnnoRif,
  Categorie.TipoAtleta,
  Categorie.Sesso,
  Categorie.AnnoNascita,
  Categorie.Categoria,
  Categorie.Età,
  Categorie.ClassificaPerAnno,
  Categorie.DescClassificaPerAnno,
  Categorie.EtaStaffetta
FROM
  Categorie
ORDER BY
  Categorie.TipoAtleta,
  Categorie.Sesso,
  Categorie.AnnoNascita DESC;
