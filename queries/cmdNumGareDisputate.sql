INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Gare Disputate" AS Descrizione,
  Sum([PresentiDTxt]) + Sum([PresentiUTxt]) AS Valore
FROM
  Statistica2
GROUP BY
  "Gare Disputate";
