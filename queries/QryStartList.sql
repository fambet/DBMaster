SELECT
  QryStampaProgramma.Turno,
  QryStampaProgramma.GaraNum,
  QryStampaProgramma.SerieCrono,
  QryStampaProgramma.GaraTxtProgramma AS DescGara,
  IIf(
    Not [Staffetta],
    Left(
      [qryStampaProgramma]![Atleta], 25
    ),
    Left(
      [qryStampaProgramma]![Atleta], 35
    )
  ) AS Atleta,
  QryStampaProgramma.Sesso,
  QryStampaProgramma.DescCategoria,
  Left(
    [qryStampaProgramma]![Società],
    35
  ) AS Società,
  [qryStampaprogramma]![TempoiscrizioneTxt] AS TempoIscrizione,
  0 AS OrdineCategoria,
  QryStampaProgramma.AtletiStaffetta,
  QryStampaProgramma.Staffetta,
  QryStampaProgramma.Veterano
FROM
  QryStampaProgramma
ORDER BY
  QryStampaProgramma.Turno,
  QryStampaProgramma.GaraNum,
  QryStampaProgramma.SerieCrono,
  IIf(
    Left([TempoIscrizioneTxt], 5) = "00.00",
    0,
    1
  ),
  QryStampaProgramma.OrdineTempoIscrizione,
  QryStampaProgramma.AnnoNascita DESC,
  QryStampaProgramma.Atleta;
