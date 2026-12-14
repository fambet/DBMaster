INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Società Iscritte" AS Descrizione,
  Count(Statistica.Società) AS Valore
FROM
  Statistica
GROUP BY
  "Società Iscritte";
