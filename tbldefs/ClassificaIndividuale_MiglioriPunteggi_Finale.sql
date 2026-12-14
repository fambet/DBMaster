CREATE TABLE [ClassificaIndividuale_MiglioriPunteggi_Finale] (
  [CodiceAtleta] VARCHAR (10),
  [IdgaraLocalità] LONG,
  [IdGara] VARCHAR (7),
  [IdLocalità] LONG,
  [Atleta] VARCHAR (50),
  [Sesso] VARCHAR (1),
  [Categoria] SHORT,
  [TempoGara] SINGLE,
  [Punteggio] DOUBLE,
  [MinG] SHORT,
  [SecG] SHORT,
  [CentG] SHORT,
  [NumGara] LONG,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodiceAtleta], [IdgaraLocalità])
)
