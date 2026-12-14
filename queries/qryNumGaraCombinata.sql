SELECT
  NumGaraCombinata.Sesso,
  NumGaraCombinata.Turno,
  CInt([Turno] & [GaraNum]) AS Ordinamento,
  NumGaraCombinata.NumGaraCombinata
FROM
  NumGaraCombinata
ORDER BY
  NumGaraCombinata.Sesso,
  NumGaraCombinata.Turno,
  CInt([Turno] & [GaraNum]);
