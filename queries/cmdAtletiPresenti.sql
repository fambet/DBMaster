INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Atleti Presenti" AS Descrizione,
  Sum([PresentiUTxt]) + Sum([PresentiDTxt]) AS Valore
FROM
  Statistica
GROUP BY
  "Atleti Presenti";
