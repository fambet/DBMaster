CREATE TABLE [TempoBase] (
  [Id] AUTOINCREMENT CONSTRAINT [Id] UNIQUE,
  [Gara] VARCHAR (7),
  [IdVasca] SHORT,
  [IdCategoria] VARCHAR (4),
  [Sesso] VARCHAR (1),
  [TempoBase] DOUBLE,
  [Min] SHORT,
  [Sec] SHORT,
  [Cent] SHORT,
  [TipoAtleta] VARCHAR (1),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([Gara], [IdVasca], [IdCategoria], [Sesso])
)
