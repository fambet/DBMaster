SELECT DISTINCTROW
  QryRisultati.IdGaraLocalità,
  QryRisultati.GaraNum,
  QryRisultati.Sesso,
  [Min] * 60 + [sec] + [cent] / 100 AS Tempo,
  QryRisultati.Categoria
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.IdGaraLocalità) = [GaraImp]
    )
  )
ORDER BY
  IIf([Min] + [Sec] = 0, 0, 1),
  [Min] * 60 + [sec] + [cent] / 100 DESC,
  QryRisultati.Categoria DESC;
