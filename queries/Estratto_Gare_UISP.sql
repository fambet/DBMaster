PARAMETERS [Inserisci ID manifestazione] Long;
SELECT
  G.[IdGaraLocalità],
  G.[IdLocalità],
  G.[Turno],
  G.[GaraNum],
  G.[IdGara],
  G.[Sesso],
  G.[Categoria],
  G.[Livello]
FROM
  GareLocalità AS G
WHERE
  G.[IdLocalità] = [Inserisci ID manifestazione]
ORDER BY
  G.[Turno],
  G.[GaraNum],
  G.[IdGaraLocalità];
