CREATE TABLE [LocalitàTurni] (
  [IdLocalità] LONG CONSTRAINT [LocalitàLocalitàTurni] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [Turno] SHORT,
  [Titolo] VARCHAR (50),
  [DataI] DATETIME,
  [Periodo] VARCHAR (1),
  [AperturaVasca] DATETIME,
  [InizioGare] DATETIME,
  [Note] LONGTEXT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Turno])
)
