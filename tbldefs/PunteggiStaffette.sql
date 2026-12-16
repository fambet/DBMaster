CREATE TABLE [PunteggiStaffette] (
  [IdLocalità] LONG CONSTRAINT [LocalitàPunteggiStaffette] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [Graduatoria] SHORT,
  [Punteggio] SHORT,
  [Punteggio2] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Graduatoria])
)
