SELECT
  G.[IdLocalità] AS IdManifestazione,
  G.Turno,
  R.SerieCrono,
  G.[IdGaraLocalità] AS IdGara,
  G.GaraNum,
  G.IdGara AS CodGara,
  Max(
    (
      CLng(
        Nz(R.[Min], 0)
      ) * 60 + Nz(R.[Sec], 0)
    )
  ) AS NuotoSec,
  Max(
    (
      CLng(
        Nz(R.[Min], 0)
      ) * 60 + Nz(R.[Sec], 0)
    ) * 100 + Nz(R.[Cent], 0)
  ) AS TempoCentesimi,
  IIf(
    Nz(G.intervalloGara, 0) = 0,
    Nz(L.Intervallo, 0),
    G.intervalloGara
  ) AS IntervalloSec
FROM
  (
    [GareLocalità] AS G
    INNER JOIN [MeetingIscrizioni] AS R ON G.[IdGaraLocalità] = R.[IdGaraLocalità]
  )
  INNER JOIN [Località] AS L ON G.[IdLocalità] = L.[IdLocalità]
WHERE
  R.SerieCrono > 0
  AND R.GaraAssente = False
  AND R.AssenzaOnLine = False
  AND G.Livello IN ('B', 'D', 'S', 'F')
GROUP BY
  G.[IdLocalità],
  G.Turno,
  R.SerieCrono,
  G.[IdGaraLocalità],
  G.GaraNum,
  G.IdGara,
  G.intervalloGara,
  L.Intervallo
UNION ALL
SELECT
  G.[IdLocalità] AS IdManifestazione,
  G.Turno,
  R.SerieCrono,
  G.[IdGaraLocalità] AS IdGara,
  G.GaraNum,
  G.IdGara AS CodGara,
  Max(
    (
      CLng(
        Nz(R.[Min], 0)
      ) * 60 + Nz(R.[Sec], 0)
    )
  ) AS NuotoSec,
  Max(
    (
      CLng(
        Nz(R.[Min], 0)
      ) * 60 + Nz(R.[Sec], 0)
    ) * 100 + Nz(R.[Cent], 0)
  ) AS TempoCentesimi,
  IIf(
    Nz(G.intervalloGara, 0) = 0,
    Nz(L.Intervallo, 0),
    G.intervalloGara
  ) AS IntervalloSec
FROM
  (
    [GareLocalità] AS G
    INNER JOIN [Staffette] AS R ON G.[IdGaraLocalità] = R.[IdGaraLocalità]
  )
  INNER JOIN [Località] AS L ON G.[IdLocalità] = L.[IdLocalità]
WHERE
  R.SerieCrono > 0
  AND R.GaraAssente = False
  AND R.AssenzaOnLine = False
  AND G.Livello IN ('B', 'D', 'S', 'F')
GROUP BY
  G.[IdLocalità],
  G.Turno,
  R.SerieCrono,
  G.[IdGaraLocalità],
  G.GaraNum,
  G.IdGara,
  G.intervalloGara,
  L.Intervallo;
