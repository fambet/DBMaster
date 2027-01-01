SELECT
  Passaggi.Id,
  Passaggi.Distanza,
  Passaggi.Ore,
  Passaggi.Min,
  Passaggi.Sec,
  Passaggi.Cent,
  Passaggi.Tempo,
  Passaggi.IdGaraLocalità,
  Passaggi.CodiceAtleta,
  Passaggi.Valido,
  Passaggi.NumPassaggio,
  Passaggi.Registrazione,
  Passaggi.PassaggioPost,
  Passaggi.Parziale
FROM
  GareLocalità
  INNER JOIN Passaggi ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
WHERE
  (
    (
      (Passaggi.CodiceAtleta) = PassaggiAtletaInUso()
    )
    AND (
      (GareLocalità.IdGaraLocalità) = PassaggiGaraInUso()
    )
  )
ORDER BY
  Passaggi.Distanza;
