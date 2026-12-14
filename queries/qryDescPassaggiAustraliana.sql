SELECT
  DescPassaggiAustraliana.IdGaraLocalità,
  DescPassaggiAustraliana.NumPassaggio,
  DescPassaggiAustraliana.DescPassaggio
FROM
  DescPassaggiAustraliana
WHERE
  (
    (
      (
        DescPassaggiAustraliana.IdGaraLocalità
      ) = [forms]![Località]![LocalitàGare]![IdGaraLocalità]
    )
  )
ORDER BY
  DescPassaggiAustraliana.NumPassaggio;
