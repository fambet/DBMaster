CREATE TABLE [ClassificaSocietàTot] (
  [CodSocietà] VARCHAR (255),
  [IdLocalità] LONG,
  [Piazzamento] LONG,
  [Punteggio] DOUBLE,
  [IdFascia] LONG,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodSocietà], [IdLocalità])
)
