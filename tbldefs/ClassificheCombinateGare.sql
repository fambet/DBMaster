CREATE TABLE [ClassificheCombinateGare] (
  [IdLocalità] LONG,
  [Numero] SHORT,
  [IdGara] VARCHAR (7) CONSTRAINT [DistanzeClassificheCombinateGare] REFERENCES [Distanze] ([IdGara]) ON UPDATE CASCADE  ON DELETE CASCADE ,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Numero], [IdGara])
)
