CREATE TABLE [DescrizioneValidità] (
  [Opzione] SHORT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Descrizione] VARCHAR (20),
  [Sigla] VARCHAR (6),
  [SiglaFin] VARCHAR (1)
)
