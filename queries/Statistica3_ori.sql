SELECT DISTINCT
  DistanzeTemp.GaraNum,
  "   " & [Distanze]![Descrizione] AS DescGaraTxt,
  IIf(
    [SqualificheD] Is Not Null, [SqualificheD],
    0
  ) AS SqualificheDTxt,
  IIf(
    [SqualificheU] Is Not Null, [SqualificheU],
    0
  ) AS SqualificheUTxt,
  IIf(
    [SqualificheStaff] Is Not Null, [SqualificheStaff],
    0
  ) AS SqualificheStaffTxt,
  IIf([RitiriD] Is Not Null, [RitiriD], 0) AS RitiriDTxt,
  IIf([RitiriU] Is Not Null, [RitiriU], 0) AS RitiriuTxt
FROM
  (
    Distanze
    INNER JOIN (
      (
        (
          (
            DistanzeTemp
            LEFT JOIN RitiriDonne ON DistanzeTemp.IdGara = RitiriDonne.IdGara
          )
          LEFT JOIN RitiriUomini ON DistanzeTemp.IdGara = RitiriUomini.IdGara
        )
        LEFT JOIN SqualificheDonne ON DistanzeTemp.IdGara = SqualificheDonne.IdGara
      )
      LEFT JOIN SqualificheUomini ON DistanzeTemp.IdGara = SqualificheUomini.IdGara
    ) ON Distanze.IdGara = DistanzeTemp.IdGara
  )
  LEFT JOIN SqualificheStaffette ON DistanzeTemp.IdGara = SqualificheStaffette.IdGara;
