CREATE TABLE [Combinata] (
  [IdCombinata] SHORT,
  [IdLocalità] LONG CONSTRAINT [LocalitàCombinata] REFERENCES [Località] ([IdLocalità]) ON DELETE CASCADE ,
  [CodiceAtleta] VARCHAR (16) CONSTRAINT [MeetingAtletiCombinata] REFERENCES [MeetingAtleti] ([CodiceAtleta]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [TempoCombinata] SINGLE,
  [ClCombinata] SHORT,
  [ClAssolutaCombinata] SHORT,
  [PunteggioCombinata] SINGLE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdCombinata], [IdLocalità], [CodiceAtleta])
)
