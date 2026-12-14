SELECT
  QryConteggioAtletiPerFasciaAgonisti.CodSocietà,
  Max(
    QryConteggioAtletiPerFasciaAgonisti.NumAtleti
  ) AS Atleti INTO AtletiSocietàCoppaToscanaAgonisti
FROM
  QryConteggioAtletiPerFasciaAgonisti
GROUP BY
  QryConteggioAtletiPerFasciaAgonisti.CodSocietà;
