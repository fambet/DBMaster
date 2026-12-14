INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Atleti Iscritti" AS Descrizione,
  Sum([IscrittiUTxt]) + Sum([IscrittidTxt]) AS Valore
FROM
  Statistica
GROUP BY
  "Atleti Iscritti";
