CREATE TABLE [ClSocietaAggiuntiva] (
  [IDClSocietaAggiuntiva] AUTOINCREMENT,
  [IdLocalità] LONG CONSTRAINT [LocalitàClSocietaAggiuntiva] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [TipoClassifica] VARCHAR (1),
  [CodSocietà] VARCHAR (15),
  [Oro] SHORT,
  [Argento] SHORT,
  [Bronzo] SHORT,
  [Punti] SINGLE,
  [TipoAtleti] VARCHAR (1),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [TipoClassifica], [CodSocietà])
)
