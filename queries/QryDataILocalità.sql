SELECT
  GareLocalità.IdLocalità,
  Min(GareLocalità.DataI) AS DataInizio
FROM
  GareLocalità
GROUP BY
  GareLocalità.IdLocalità;
