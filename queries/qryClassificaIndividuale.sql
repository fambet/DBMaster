SELECT
  ClassificaIndividuale.Atleta,
  ClassificaIndividuale.Piazzamento,
  ClassificaIndividuale.Sesso,
  ClassificaIndividuale.Categoria,
  ClassificaIndividuale.Punti,
  ClassificaIndividuale.TotaleGareValide,
  ClassificaIndividuale.Ori
FROM
  ClassificaIndividuale
ORDER BY
  ClassificaIndividuale.Sesso,
  ClassificaIndividuale.Categoria,
  ClassificaIndividuale.Punti DESC,
  ClassificaIndividuale.TotaleGareValide DESC,
  ClassificaIndividuale.Ori DESC;
