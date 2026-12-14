INSERT INTO RisultatiSocietaAppoggio (
  IdLocalità, CodSocietà, Società, Categoria,
  Punteggio, Turno, Oro, Argento, Bronzo,
  TipoGara, OrdinePunteggio, PuntiTab,
  TipoAtleti
)
SELECT
  QryRisultatiSocietàUP2.[IdLocalità],
  QryRisultatiSocietàUP2.[CodSocietà],
  QryRisultatiSocietàUP2.[Società],
  QryRisultatiSocietàUP2.[Categoria],
  QryRisultatiSocietàUP2.[Punteggio],
  QryRisultatiSocietàUP2.[Turno],
  QryRisultatiSocietàUP2.[Oro],
  QryRisultatiSocietàUP2.[Argento],
  QryRisultatiSocietàUP2.[Bronzo],
  QryRisultatiSocietàUP2.[TipoGara],
  QryRisultatiSocietàUP2.[OrdinePunteggio],
  QryRisultatiSocietàUP2.[PuntiTab],
  QryRisultatiSocietàUP2.[TipoAtleti]
FROM
  QryRisultatiSocietàUP2;
