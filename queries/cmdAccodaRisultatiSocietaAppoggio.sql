INSERT INTO RisultatiSocietaAppoggio (
  IdLocalità, CodSocietà, Società, Categoria,
  Punteggio, Turno, Oro, Argento, Bronzo,
  TipoGara, OrdinePunteggio, PuntiTab,
  TipoAtleti
)
SELECT
  QryRisultatiSocietàU.[IdLocalità],
  QryRisultatiSocietàU.[CodSocietà],
  QryRisultatiSocietàU.[Società],
  QryRisultatiSocietàU.[Categoria],
  QryRisultatiSocietàU.[Punteggio],
  QryRisultatiSocietàU.[Turno],
  QryRisultatiSocietàU.[Oro],
  QryRisultatiSocietàU.[Argento],
  QryRisultatiSocietàU.[Bronzo],
  QryRisultatiSocietàU.[TipoGara],
  QryRisultatiSocietàU.[OrdinePunteggio],
  QryRisultatiSocietàU.[PuntiTab],
  QryRisultatiSocietàU.[TipoAtleti]
FROM
  QryRisultatiSocietàU;
