CREATE TABLE [ClassificaSocietaTempFiltro] (
  [IdLocalità] LONG,
  [CodSocietà] VARCHAR (12),
  [IdGaraLocalità] LONG,
  [IdGara] VARCHAR (50),
  [CodiceAtleta] VARCHAR (12),
  [Punteggio] DOUBLE,
  [IdFascia] SHORT,
  [Piazzamento] SHORT,
  [Turno] SHORT,
  [Sesso] VARCHAR (1),
  [Categoria] VARCHAR (4),
  [Registrazione] LONG,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [CodSocietà])
)
