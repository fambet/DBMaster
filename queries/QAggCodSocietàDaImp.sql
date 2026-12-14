UPDATE
  QSocietàDaImportare
  INNER JOIN Società ON [QSocietàDaImportare].[Società] = [Società].[Società]
SET
  QSocietàDaImportare.CodSocietàNew = [Società]![CodSocietà];
