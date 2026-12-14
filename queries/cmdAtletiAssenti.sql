INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Atleti Assenti" AS Descrizione,
  Sum([IscrittiUTxt]) + Sum([IscrittidTxt]) - Sum([PresentiUTxt]) - Sum([PresentiDTxt]) AS Valore
FROM
  Statistica
GROUP BY
  "Atleti Assenti";
