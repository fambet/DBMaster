SELECT DISTINCT
  DistanzeTemp.GaraNum,
  "   " & [Distanze]![Descrizione] AS DescGaraTxT,
  IIf(
    [IscrittiD] Is Not Null, [IscrittiD],
    0
  ) AS IscrittiDTxt,
  IIf(
    [IscrittiU] Is Not Null, [IscrittiU],
    0
  ) AS IscrittiUTxt,
  IIf(
    [PresentiD] Is Not Null, [PresentiD],
    0
  ) AS PresentiDTxt,
  IIf(
    [PresentiU] Is Not Null, [PresentiU],
    0
  ) AS PresentiUTxt,
  [IscrittiDTxt] + [IscrittiUtxt] AS TotIscritti,
  [PresentiDTxt] + [PresentiUtxt] AS TotPresenti
FROM
  Distanze
  INNER JOIN (
    (
      (
        (
          DistanzeTemp
          LEFT JOIN IscrittiDonnePerGara ON DistanzeTemp.IdGara = IscrittiDonnePerGara.IdGara
        )
        LEFT JOIN IscrittiUominiPerGara ON DistanzeTemp.IdGara = IscrittiUominiPerGara.IdGara
      )
      LEFT JOIN PresentiDonnePerGara ON DistanzeTemp.IdGara = PresentiDonnePerGara.IdGara
    )
    LEFT JOIN PresentiUominiPerGara ON DistanzeTemp.IdGara = PresentiUominiPerGara.IdGara
  ) ON Distanze.IdGara = DistanzeTemp.IdGara
WHERE
  (
    (
      (Distanze.Staffetta) = No
    )
  );
