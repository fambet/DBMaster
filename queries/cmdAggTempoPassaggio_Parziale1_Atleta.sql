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
      (Passaggi.IdGaraLocalità) = [forms]![RisultatiConRegistrazione]![IdGaraLocalità]
    )
    AND (
      (Passaggi.CodiceAtleta) = [forms]![RisultatiConRegistrazione]![CodiceAtleta]
    )
    AND (
      (Passaggi.NumPassaggio) = 1
    )
  );
