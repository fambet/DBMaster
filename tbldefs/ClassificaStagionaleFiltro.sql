CREATE TABLE [ClassificaStagionaleFiltro] (
  [CodSocietà] VARCHAR (20) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [IdLocalità] LONG,
  [Punteggio] DOUBLE,
  [TipoCampionato] SHORT,
  [Oro] SHORT,
  [Argento] SHORT,
  [Bronzo] SHORT,
  [PunteggioGare] DOUBLE
)
