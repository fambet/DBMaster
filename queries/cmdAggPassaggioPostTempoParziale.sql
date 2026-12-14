UPDATE
  GareLocalità
  INNER JOIN (
    Passaggi
    INNER JOIN Passaggi AS Passaggi_1 ON (
      Passaggi.IdGaraLocalità = Passaggi_1.IdGaraLocalità
    )
    AND (
      Passaggi.CodiceAtleta = Passaggi_1.CodiceAtleta
    )
    AND (
      Passaggi.NumPassaggio = Passaggi_1.PassaggioPost
    )
  ) ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
SET
  Passaggi.Parziale = Format(
    (
      (
        [Passaggi]![Min] * 60 + [Passaggi]![Sec] + [Passaggi]![Cent] / 100
      ) -(
        [Passaggi_1]![Min] * 60 + [Passaggi_1]![Sec] + [Passaggi_1]![Cent] / 100
      )
    ),
    "#.00"
  )
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
