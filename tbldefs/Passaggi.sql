CREATE TABLE [Passaggi] (
  [Id] AUTOINCREMENT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [IdGaraLocalità] LONG CONSTRAINT [GareLocalitàPassaggi] REFERENCES [GareLocalità] ([IdGaraLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [CodiceAtleta] VARCHAR (15),
  [Distanza] SHORT,
  [Tempo] VARCHAR (10),
  [Ore] SHORT,
  [Min] SHORT,
  [Sec] SHORT,
  [Cent] SHORT,
  [Valido] BIT,
  [Parziale] VARCHAR (10),
  [Registrazione] LONG,
  [NumPassaggio] SHORT,
  [UltimoPassaggio] BIT,
  [PassaggioPost] SHORT,
  [Squalifica] BIT
)
