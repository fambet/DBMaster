SELECT
  QryConteggioAtletiPerFasciaFin.CodSocietà,
  QryConteggioAtletiPerFasciaFin.Società,
  Max(
    QryConteggioAtletiPerFasciaFin.NumAtleti
  ) AS Atleti INTO AtletiSocietàCoppaToscana
FROM
  QryConteggioAtletiPerFasciaFin
GROUP BY
  QryConteggioAtletiPerFasciaFin.CodSocietà,
  QryConteggioAtletiPerFasciaFin.Società;
