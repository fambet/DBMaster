CREATE TABLE [PTSequenza] (
  [IdManifestazione] LONG,
  [Turno] LONG,
  [Ordine] LONG,
  [SerieCrono] LONG,
  [IdPausa] LONG,
  [Tipo] VARCHAR (8),
  [Voce] VARCHAR (255),
  [InizioPrevisto] DATETIME,
  [FinePrevista] DATETIME,
  [DurataSec] LONG,
  [Nota] VARCHAR (120),
   CONSTRAINT [PK_PTSequenza] PRIMARY KEY ([IdManifestazione], [Turno], [Ordine])
)
