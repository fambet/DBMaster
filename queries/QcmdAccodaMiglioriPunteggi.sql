INSERT INTO MiglioriPunteggi (
  Sesso, Categoria, CodiceAtleta, Atleta,
  TotPunti, Ori, SL, DO, RA, FA, MI
)
SELECT
  [QryMiglioriPunteggiPerStile].[Sesso],
  [QryMiglioriPunteggiPerStile].[Categoria],
  [QryMiglioriPunteggiPerStile].[CodiceAtleta],
  [QryMiglioriPunteggiPerStile].[Atleta],
  [QryMiglioriPunteggiPerStile].[TotPunti],
  NZ([Ori], 0) AS Vittorie,
  [QryMiglioriPunteggiPerStile].[SL],
  [QryMiglioriPunteggiPerStile].[DO],
  [QryMiglioriPunteggiPerStile].[RA],
  [QryMiglioriPunteggiPerStile].[FA],
  [QryMiglioriPunteggiPerStile].[MI]
FROM
  QryMiglioriPunteggiPerStile
  LEFT JOIN QryMiglioriPunteggiOri ON [QryMiglioriPunteggiPerStile].[CodiceAtleta] = [QryMiglioriPunteggiOri].[CodiceAtleta]
WHERE
  (
    (
      (
        [QryMiglioriPunteggiPerStile].[TotPunti]
      ) > 0
    )
  )
ORDER BY
  [QryMiglioriPunteggiPerStile].[Sesso],
  [QryMiglioriPunteggiPerStile].[Categoria],
  [QryMiglioriPunteggiPerStile].[TotPunti] DESC,
  NZ([Ori], 0) DESC;
