INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Ritiri" AS Descrizione,
  Sum([RitiriDTxt]) + Sum([RitiriUTxt]) AS Valore
FROM
  Statistica3
GROUP BY
  "Ritiri";
