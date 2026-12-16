CREATE TABLE [Punteggi] (
  [IdLocalità] LONG CONSTRAINT [LocalitàPunteggi] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [Graduatoria] SHORT,
  [Punteggio] SHORT,
  [PuntiCombinata] SHORT,
  [Punteggio2] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Graduatoria])
)
