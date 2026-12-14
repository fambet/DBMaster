TRANSFORM
  NZ(
    Max([PuntiTab]),
    0
  ) AS Punti
SELECT
  [StoricoGare].[Sesso],
  [StoricoGare].[CategoriaGara] AS Categoria,
  [StoricoGare].[CodiceAtleta],
  [StoricoGare].[Atleta],
  Sum([Punti]) AS TotPunti
FROM
  StoricoGare
  INNER JOIN Distanze ON [StoricoGare].[Gara] = [Distanze].[IdGara]
WHERE
  (
    (
      ([StoricoGare].[CategoriaGara]) Is Not Null
    )
    And (
      ([StoricoGare].[Stagione]) = [Forms]![ClassificheStagionali]![Stagione]
    )
    And (
      ([StoricoGare].[TipoCampionato]) = [Forms]![ClassificheStagionali]![TipoCampionato]
    )
  )
GROUP BY
  [StoricoGare].[Sesso],
  [StoricoGare].[CategoriaGara],
  [StoricoGare].[CodiceAtleta],
  [StoricoGare].[Atleta]
PIVOT
  [Distanze].[Stile] In ("SL", "DO", "RA", "FA", "MI");
