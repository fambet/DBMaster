SELECT DISTINCT
  [QryRisultati3_Bis].[IdLocalità],
  [QryRisultati3_Bis].[DescLocalità],
  [QryRisultati3_Bis].[CodSocietà],
  [QryRisultati3_Bis].[Società],
  Count(
    [QryRisultati3_Bis].[CodiceAtleta]
  ) AS NumAtleti
FROM
  QryRisultati3_Bis
GROUP BY
  [QryRisultati3_Bis].[IdLocalità],
  [QryRisultati3_Bis].[DescLocalità],
  [QryRisultati3_Bis].[CodSocietà],
  [QryRisultati3_Bis].[Società];
