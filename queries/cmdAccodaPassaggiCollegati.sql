INSERT INTO PassaggiCollegati (
  IdGaraLocalità, CodiceAtleta, NumPassaggio,
  PassaggioPost, Ore, Min, Sec, Cent
)
SELECT
  Passaggi.IdGaraLocalità,
  Passaggi.CodiceAtleta,
  Passaggi.NumPassaggio,
  Passaggi_1.NumPassaggio AS PassaggioPost,
  Passaggi_1.Ore,
  Passaggi_1.Min,
  Passaggi_1.Sec,
  Passaggi_1.Cent
FROM
  GareLocalità
  INNER JOIN (
    Passaggi
    INNER JOIN Passaggi AS Passaggi_1 ON (
      Passaggi.IdGaraLocalità = Passaggi_1.IdGaraLocalità
    )
    AND (
      Passaggi.CodiceAtleta = Passaggi_1.CodiceAtleta
    )
  ) ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
WHERE
  (
    (
      (Passaggi_1.NumPassaggio) > [Passaggi]![NumPassaggio]
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  )
ORDER BY
  Passaggi.IdGaraLocalità,
  Passaggi.CodiceAtleta,
  Passaggi.NumPassaggio,
  Passaggi_1.NumPassaggio;
