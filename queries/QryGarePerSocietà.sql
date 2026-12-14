SELECT
  [RisultatiGen].[Idlocalità],
  [RisultatiGen].[DescLocalità],
  [RisultatiGen].[CodSocietà],
  [RisultatiGen].[Società],
  [RisultatiGen].[Staffetta],
  [RisultatiGen].[CodiceAtleta],
  Count(
    [RisultatiGen].[IdgaraLocalità]
  ) AS NumGare
FROM
  RisultatiGen
GROUP BY
  [RisultatiGen].[Idlocalità],
  [RisultatiGen].[DescLocalità],
  [RisultatiGen].[CodSocietà],
  [RisultatiGen].[Società],
  [RisultatiGen].[Staffetta],
  [RisultatiGen].[CodiceAtleta];
