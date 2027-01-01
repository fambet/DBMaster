UPDATE
  Passaggi
SET
  Passaggi.Parziale = Format(
    (
      [Passaggi]![Min] * 60 + [Passaggi]![Sec] + [Passaggi]![Cent] / 100
    ),
    "#.00"
  )
WHERE
  (
    (
      (Passaggi.IdGaraLocalità) = PassaggiGaraInUso()
    )
    AND (
      (Passaggi.CodiceAtleta) = PassaggiAtletaInUso()
    )
    AND (
      (Passaggi.NumPassaggio) = 1
    )
  );
