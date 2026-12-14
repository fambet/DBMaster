CREATE TABLE [ClStagionaleSocietàSel] (
  [IdLocalità] LONG,
  [CodSocietà] VARCHAR (50),
  [TipoCampionato] SHORT,
  [Punteggio] DOUBLE,
  [Piazzamento] LONG,
  [Oro] SHORT,
  [Argento] SHORT,
  [Bronzo] SHORT,
  [PunteggioGare] DOUBLE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [CodSocietà])
)
