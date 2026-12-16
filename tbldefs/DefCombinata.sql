CREATE TABLE [DefCombinata] (
  [IdCombinata] SHORT,
  [IdLocalità] LONG CONSTRAINT [LocalitàDefCombinata] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [IdGara] VARCHAR (7),
  [Penalita] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [IdGara])
)
