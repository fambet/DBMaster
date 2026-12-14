CREATE TABLE [RegioniAggiunte] (
  [Codice] VARCHAR (3) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Regione] VARCHAR (50),
  [Nazione] VARCHAR (3),
  [DescNazione] VARCHAR (50),
  [Straniera] BIT,
  [Europea] BIT
)
