CREATE TABLE [CombinataPenalitaSqualifiche] (
  [IdGaraLocalità] LONG,
  [Categoria] VARCHAR (50),
  [TempoGara] DOUBLE,
  [OreG] SHORT,
  [MinG] SHORT,
  [SecG] SHORT,
  [CentG] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdGaraLocalità], [Categoria])
)
