CREATE TABLE [TempiRecordMondiali] (
  [Id] AUTOINCREMENT CONSTRAINT [Id] UNIQUE,
  [Gara] VARCHAR (10),
  [IdVasca] SHORT,
  [IdCategoria] VARCHAR (4),
  [Sesso] VARCHAR (1),
  [TempoRecord] DOUBLE,
  [Min] SHORT,
  [Sec] SHORT,
  [Cent] SHORT,
  [TipoRecord] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([Gara], [IdVasca], [IdCategoria], [Sesso])
)
