SELECT DISTINCT
  ProgrammaGare.GaraNum,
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
    (
      (
        (
          (
            Distanze
            INNER JOIN ProgrammaGare ON Distanze.IdGara = ProgrammaGare.IdGara
          )
          LEFT JOIN SqualificheStaffette ON ProgrammaGare.IdGara = SqualificheStaffette.IdGara
        )
        LEFT JOIN RitiriDonne ON ProgrammaGare.IdGara = RitiriDonne.IdGara
      )
      LEFT JOIN RitiriUomini ON ProgrammaGare.IdGara = RitiriUomini.IdGara
    )
    LEFT JOIN SqualificheDonne ON ProgrammaGare.IdGara = SqualificheDonne.IdGara
  )
  LEFT JOIN SqualificheUomini ON ProgrammaGare.IdGara = SqualificheUomini.IdGara;
