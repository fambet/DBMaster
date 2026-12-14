SELECT
  [MiglioriPunteggi].[Piazzamento],
  [MiglioriPunteggi].[Sesso],
  [MiglioriPunteggi].[Categoria],
  [MiglioriPunteggi].[CodiceAtleta],
  [MiglioriPunteggi].[Atleta],
  [MiglioriPunteggi].[TotPunti],
  [MiglioriPunteggi].[Ori],
  [MiglioriPunteggi].[SL],
  [MiglioriPunteggi].[DO],
  [MiglioriPunteggi].[RA],
  [MiglioriPunteggi].[FA],
  [MiglioriPunteggi].[MI]
FROM
  MiglioriPunteggi
ORDER BY
  [MiglioriPunteggi].[Sesso],
  [MiglioriPunteggi].[Categoria],
  [MiglioriPunteggi].[TotPunti] DESC,
  [MiglioriPunteggi].[Ori] DESC;
