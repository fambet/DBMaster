CREATE TABLE [ClassificaSocietà] (
  [CodSocietà] VARCHAR (255),
  [IdLocalità] LONG CONSTRAINT [LocalitàClassificaSocietà] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [Piazzamento] LONG,
  [Punteggio] SINGLE,
  [Oro] SHORT,
  [Argento] SHORT,
  [Bronzo] SHORT,
  [Note] VARCHAR (50),
  [IdFascia] LONG,
  [Base] SINGLE,
  [NumGare] SHORT,
  [Punteggio2] SINGLE,
  [NumGareP2] SHORT,
  [TipoAtleti] VARCHAR (1),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodSocietà], [IdLocalità])
)
