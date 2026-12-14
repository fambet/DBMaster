INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Assenza Gare" AS Descrizione,
  Sum([TotIscritti]) - Sum([TotPresenti]) AS Valore
FROM
  Statistica2
GROUP BY
  "Assenza Gare";
