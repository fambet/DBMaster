CREATE TABLE [ClassificaIndividualeFiltro] (
  [CodiceAtleta] VARCHAR (10) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [IdGara] VARCHAR (7),
  [Atleta] VARCHAR (50),
  [Sesso] VARCHAR (1),
  [Categoria] SHORT,
  [TempoGara] SINGLE,
  [Punteggio] DOUBLE,
  [MinG] SHORT,
  [SecG] SHORT,
  [CentG] SHORT,
  [IdgaraLocalità] LONG,
  [IdLocalità] LONG
)
