CREATE TABLE [Regioni] (
  [Ordinamento] SHORT,
  [Codice] VARCHAR (3) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Regione] VARCHAR (50),
  [Sigla] VARCHAR (3),
  [Nazionale] SHORT,
  [Nazione] VARCHAR (3),
  [DescNazione] VARCHAR (50),
  [Straniera] BIT,
  [Europea] BIT
)
