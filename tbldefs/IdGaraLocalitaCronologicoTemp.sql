CREATE TABLE [IdGaraLocalitaCronologicoTemp] (
  [IdLocalità] LONG,
  [Turno] SHORT,
  [GaraNum] SHORT,
  [SerieCrono] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Turno], [SerieCrono])
)
