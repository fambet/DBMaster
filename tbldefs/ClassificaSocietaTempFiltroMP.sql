CREATE TABLE [ClassificaSocietaTempFiltroMP] (
  [IdGaraLocalità] LONG,
  [CodSocietà] VARCHAR (12),
  [IdGara] VARCHAR (50),
  [IdLocalità] LONG,
  [CodiceAtleta] VARCHAR (12),
  [Punteggio] DOUBLE,
  [IdFascia] SHORT,
  [Piazzamento] SHORT,
  [Turno] SHORT,
  [Sesso] VARCHAR (1),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodSocietà], [IdGara])
)
