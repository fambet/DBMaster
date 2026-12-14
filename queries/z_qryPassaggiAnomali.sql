SELECT
  Passaggi.Registrazione,
  GareLocalità.IdGara,
  Max(Passaggi.Distanza) AS MaxDiDistanza
FROM
  GareLocalità
  INNER JOIN Passaggi ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
GROUP BY
  Passaggi.Registrazione,
  GareLocalità.IdGara
HAVING
  (
    (
      (GareLocalità.IdGara) Like "100*"
    )
    AND (
      (
        Max(Passaggi.Distanza)
      ) = 50
    )
  );
