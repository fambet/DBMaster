INSERT INTO StatisticaTxt (FineGruppo, Descrizione, Valore)
SELECT
  True AS FineGruppo,
  "Società Presenti" AS Descrizione,
  Count(Statistica.Società) AS Valore
FROM
  Statistica
WHERE
  (
    (
      ([PresentiUTxt] + [PresentiDtxt]) > 0
    )
  )
GROUP BY
  True,
  "Società Presenti";
