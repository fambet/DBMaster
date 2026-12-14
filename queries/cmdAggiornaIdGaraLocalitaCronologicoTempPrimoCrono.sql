UPDATE
  IdGaraLocalitaCronologicoTemp
SET
  IdGaraLocalitaCronologicoTemp.GaraNum = 1
WHERE
  (
    (
      (
        IdGaraLocalitaCronologicoTemp.SerieCrono
      ) = 1
    )
  );
