CREATE TABLE [Distanze] (
  [IdGara] VARCHAR (7) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Ordinamento] DOUBLE,
  [Gara] VARCHAR (12),
  [Stile] VARCHAR (2),
  [Descrizione] VARCHAR (50),
  [Staffetta] BIT,
  [Decrescente] BIT,
  [DescEng] VARCHAR (50),
  [Metri] SHORT,
  [CodiceFin] VARCHAR (2)
)
