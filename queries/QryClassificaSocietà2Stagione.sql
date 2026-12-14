SELECT
  ClassificaStagionale.CodSocietà,
  ClassificaStagionale.Punteggio,
  ClassificaStagionale.Punteggio AS Punti,
  ClassificaStagionale.Oro,
  ClassificaStagionale.Argento,
  ClassificaStagionale.Bronzo,
  ClassificaStagionale.Piazzamento
FROM
  ClassificaStagionale
WHERE
  (
    (
      (ClassificaStagionale.Punteggio) > 0
    )
  )
ORDER BY
  ClassificaStagionale.Punteggio DESC,
  ClassificaStagionale.Oro DESC,
  ClassificaStagionale.Argento DESC,
  ClassificaStagionale.Bronzo DESC;
