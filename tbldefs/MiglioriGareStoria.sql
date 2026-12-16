CREATE TABLE [MiglioriGareStoria] (
  [Gara] VARCHAR (7),
  [CodiceAtleta] VARCHAR (10),
  [Tempo] VARCHAR (255),
  [IdGara] AUTOINCREMENT CONSTRAINT [IdGara] UNIQUE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([Gara], [CodiceAtleta])
)
