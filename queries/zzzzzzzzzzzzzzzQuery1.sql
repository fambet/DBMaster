SELECT
  CSng([Parziale]) AS Espr1,
  GareLocalità.IdGara,
  Passaggi.Distanza,
  Passaggi.Registrazione
FROM
  GareLocalità
  INNER JOIN Passaggi ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = 8
    )
  )
ORDER BY
  CSng([Parziale]);
