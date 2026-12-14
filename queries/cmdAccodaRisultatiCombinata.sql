INSERT INTO Combinata (
  IDCombinata, IdLocalità, CodiceAtleta,
  TempoCombinata
)
SELECT
  CombinataDettaglio.IdCombinata,
  CombinataDettaglio.IdLocalità,
  CombinataDettaglio.CodiceAtleta,
  Sum(CombinataDettaglio.TempoGara) AS TempoCombinata
FROM
  CombinataDettaglio
GROUP BY
  CombinataDettaglio.IdCombinata,
  CombinataDettaglio.IdLocalità,
  CombinataDettaglio.CodiceAtleta;
