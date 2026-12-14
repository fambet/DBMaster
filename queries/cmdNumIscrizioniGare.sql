INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Iscrizioni Gare" AS Descrizione,
  Sum([IscrittiDTxt]) + Sum([IscrittiUTxt]) AS Valore
FROM
  Statistica2
GROUP BY
  "Iscrizioni Gare";
