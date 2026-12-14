SELECT
  ClassificaStagionale.*,
  Format(
    [Punteggio] / [NumGare], "Standard"
  ) AS Media
FROM
  ClassificaStagionale;
