INSERT INTO RisultatiSocietaAppoggio (
  IdLocalità, CodSocietà, Società, Categoria,
  Punteggio, Turno, Oro, Argento, Bronzo,
  TipoGara, OrdinePunteggio, PuntiTab
)
SELECT
  QryRisultatiSocietàUPerformance.[IdLocalità],
  QryRisultatiSocietàUPerformance.[CodSocietà],
  QryRisultatiSocietàUPerformance.[Società],
  QryRisultatiSocietàUPerformance.[Categoria],
  QryRisultatiSocietàUPerformance.[Punteggio],
  QryRisultatiSocietàUPerformance.[Turno],
  QryRisultatiSocietàUPerformance.[Oro],
  QryRisultatiSocietàUPerformance.[Argento],
  QryRisultatiSocietàUPerformance.[Bronzo],
  QryRisultatiSocietàUPerformance.[TipoGara],
  QryRisultatiSocietàUPerformance.[OrdinePunteggio],
  QryRisultatiSocietàUPerformance.[PuntiTab]
FROM
  QryRisultatiSocietàUPerformance;
