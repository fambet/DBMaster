CREATE TABLE [TempiRecord] (
  [Idrecord] AUTOINCREMENT,
  [IdLocalità] LONG CONSTRAINT [LocalitàTempiRecord] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [Cat] VARCHAR (50),
  [Gara] VARCHAR (15),
  [Sesso] VARCHAR (1),
  [TempoRecord] SINGLE,
  [Atleti] VARCHAR (100)
)
