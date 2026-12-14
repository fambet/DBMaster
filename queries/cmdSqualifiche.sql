INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Squalifiche" AS Descrizione,
  Sum([SqualificheDTxt]) + Sum([SqualificheUTxt]) + Sum([SqualificheStaffTxt]) AS Valore
FROM
  Statistica3
GROUP BY
  "Squalifiche";
