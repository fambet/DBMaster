SELECT DISTINCT
  ProgrammaGare.GaraNum,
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
  (
    (
      (
        (
          Distanze
          INNER JOIN ProgrammaGare ON Distanze.IdGara = ProgrammaGare.IdGara
        )
        LEFT JOIN IscrittiDonnePerGara ON ProgrammaGare.IdGara = IscrittiDonnePerGara.IdGara
      )
      LEFT JOIN IscrittiUominiPerGara ON ProgrammaGare.IdGara = IscrittiUominiPerGara.IdGara
    )
    LEFT JOIN PresentiDonnePerGara ON ProgrammaGare.IdGara = PresentiDonnePerGara.IdGara
  )
  LEFT JOIN PresentiUominiPerGara ON ProgrammaGare.IdGara = PresentiUominiPerGara.IdGara
WHERE
  (
    (
      (Distanze.Staffetta) = No
    )
  );
