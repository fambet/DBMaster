SELECT
  [QryConteggioAtletiPerFascia].[CodSocietà],
  Max(
    [QryConteggioAtletiPerFascia].[NumAtleti]
  ) AS Atleti INTO AtletiSocietàCoppaToscana
FROM
  QryConteggioAtletiPerFascia
GROUP BY
  [QryConteggioAtletiPerFascia].[CodSocietà];
