CREATE TABLE [TempiRecordMondialiStaffette] (
  [Id] AUTOINCREMENT CONSTRAINT [Id] UNIQUE,
  [Sesso] VARCHAR (50),
  [Gara] VARCHAR (7),
  [IdVasca] SHORT,
  [IdCategoria] SHORT,
  [TempoRecord] DOUBLE,
  [Min] SHORT,
  [Sec] SHORT,
  [Cent] SHORT,
  [TipoRecord] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([Sesso], [Gara], [IdVasca], [IdCategoria])
)
