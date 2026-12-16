CREATE TABLE [TempiLimite] (
  [Id] AUTOINCREMENT,
  [IdGara] VARCHAR (7),
  [IdCategoria] LONG,
  [Sesso] VARCHAR (1),
  [TempoLimite] SINGLE,
  [Min] SHORT,
  [Sec] SHORT,
  [Cent] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdGara], [IdCategoria], [Sesso])
)
