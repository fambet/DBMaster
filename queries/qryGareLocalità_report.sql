SELECT DISTINCT
  ProgrammaGare.Turno,
  ProgrammaGare.GaraNum,
  ProgrammaGare.DescGara AS GaraTxt
FROM
  ProgrammaGare
ORDER BY
  ProgrammaGare.Turno,
  ProgrammaGare.GaraNum;
