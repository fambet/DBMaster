CREATE TABLE [PuntiFina] (
  [IDPuntiFina] SHORT,
  [Sesso] VARCHAR (1),
  [IdVasca] SHORT,
  [IdGara] VARCHAR (7),
  [TempoBase] SINGLE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([Sesso], [IdVasca], [IdGara])
)
