PARAMETERS [Forms]![ClassificheStagionali]![Stagione] Short,
[Forms]![ClassificheStagionali]![TipoCampionato] Short;
TRANSFORM
  IIf(
    Max([Punteggio]) Is Not Null,
    Max([Punteggio])& "P " & Min([TempoGara]),
    ""
  ) AS prova
SELECT
  [StoricoGare].[CodiceAtleta],
  [StoricoGare].[Atleta]
FROM
  StoricoGare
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
  [StoricoGare].[CodiceAtleta],
  [StoricoGare].[Atleta]
PIVOT
  [StoricoGare].[Gara];
