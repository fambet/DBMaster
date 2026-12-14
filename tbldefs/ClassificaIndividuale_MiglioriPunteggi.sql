CREATE TABLE [ClassificaIndividuale_MiglioriPunteggi] (
  [CodiceAtleta] VARCHAR (10),
  [IdGara] VARCHAR (7),
  [IdLocalità] LONG,
  [IdgaraLocalità] LONG,
  [Atleta] VARCHAR (50),
  [Sesso] VARCHAR (1),
  [Categoria] SHORT,
  [TempoGara] SINGLE,
  [Punteggio] DOUBLE,
  [MinG] SHORT,
  [SecG] SHORT,
  [CentG] SHORT,
  [NumGara] LONG,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodiceAtleta], [IdGara])
)
