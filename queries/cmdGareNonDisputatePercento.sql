INSERT INTO StatisticaTxt (FineGruppo, Descrizione, Valore)
SELECT
  True AS FineGruppo,
  "Percentuale Gare Non Disputate" AS Descrizione,
  Format(
    (
      1 - Sum([TotPresenti]) / Sum([TotIscritti])
    ) * 100,
    "#.00"
  ) AS Valore
FROM
  Statistica2
GROUP BY
  True,
  "Percentuale Gare Non Disputate";
