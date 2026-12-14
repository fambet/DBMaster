CREATE TABLE [ClassificaSocietaTempFiltroGaraCat] (
  [IdGaraLocalità] LONG,
  [CodSocietà] VARCHAR (12),
  [IdGara] VARCHAR (50),
  [Categoria] VARCHAR (5),
  [IdLocalità] LONG,
  [CodiceAtleta] VARCHAR (12),
  [Punteggio] DOUBLE,
  [IdFascia] SHORT,
  [Piazzamento] SHORT,
  [Turno] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodSocietà], [IdGara], [Categoria])
)
