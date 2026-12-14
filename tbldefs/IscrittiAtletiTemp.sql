CREATE TABLE [IscrittiAtletiTemp] (
  [CodiceAtleta] VARCHAR (9) CONSTRAINT [CodiceAtleta] UNIQUE,
  [Atleta] VARCHAR (50),
  [Sesso] VARCHAR (1),
  [DataNascita] DATETIME,
  [Anno] SHORT,
  [CodSocietà] VARCHAR (15),
  [IdLocalità] VARCHAR (50),
  [Id] AUTOINCREMENT,
  [Categoria] SHORT,
  [Cognome] VARCHAR (20),
  [Nome] VARCHAR (20),
  [CodiceRegione] VARCHAR (3),
  [Staffetta] BIT,
  [Online] BIT,
  [CodFiscale] VARCHAR (16)
)
