CREATE TABLE [DescIdCombinata] (
  [IDDescIdCombinata] AUTOINCREMENT,
  [IdLocalità] LONG CONSTRAINT [LocalitàDescIdCombinata] REFERENCES [Località] ([IdLocalità]) ON DELETE CASCADE ,
  [IdCombinata] SHORT,
  [DescIdCombinata] VARCHAR (50),
  [IdGaraPunteggio] VARCHAR (10),
  [IdVascaPunteggio] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [IdCombinata])
)
