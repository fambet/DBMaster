SELECT
  [IscRisSocXls].[CodSocietà],
  [IscRisSocXls].[Società],
  [IscRisSocXls].[Regione],
  [IscRisSocXls].[CodSocietàNew]
FROM
  IscRisSocXls
  LEFT JOIN Società ON [IscRisSocXls].[CodSocietà] = [Società].[CodSocietà]
WHERE
  (
    (
      Not ([IscRisSocXls].[CodSocietà]) Is Null
    )
    And (
      ([IscRisSocXls].[CodSocietàNew]) Is Null
    )
    And (
      ([Società].[CodSocietà]) Is Null
    )
  );
