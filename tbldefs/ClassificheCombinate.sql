CREATE TABLE [ClassificheCombinate] (
  [IdLocalità] LONG CONSTRAINT [LocalitàClassificheCombinate] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [Numero] SHORT,
  [Descrizione] VARCHAR (100),
  [Sesso] VARCHAR (1),
  [AtletiDaStampare] SHORT,
  [Pubblicata] BIT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Numero])
)
