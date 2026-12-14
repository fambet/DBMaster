UPDATE
  ImportOnlineNew
SET
  ImportOnlineNew.CodiceAtleta1 = IIf(
    [CodiceAtleta1] Is Not Null, [CodiceAtleta1],
    "000000"
  ),
  ImportOnlineNew.CodiceAtleta2 = IIf(
    [CodiceAtleta2] Is Not Null, [CodiceAtleta2],
    "000000"
  ),
  ImportOnlineNew.CodiceAtleta3 = IIf(
    [CodiceAtleta3] Is Not Null, [CodiceAtleta3],
    "000000"
  ),
  ImportOnlineNew.CodiceAtleta4 = IIf(
    [CodiceAtleta4] Is Not Null, [CodiceAtleta4],
    "000000"
  ),
  ImportOnlineNew.SessoAtleta = IIf(
    [ImportOnlineNew]![SessoGara] = "X",
    "Z", [ImportOnlineNew]![SessoGara]
  )
WHERE
  (
    (
      (
        ImportOnlineNew.ProgressivoStaffetta
      ) > 0
    )
  );
