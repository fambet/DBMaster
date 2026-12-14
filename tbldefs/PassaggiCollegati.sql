CREATE TABLE [PassaggiCollegati] (
  [IdGaraLocalità] LONG,
  [CodiceAtleta] VARCHAR (15),
  [NumPassaggio] SHORT,
  [PassaggioPost] SHORT,
  [Ore] SHORT,
  [Min] SHORT,
  [Sec] SHORT,
  [Cent] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdGaraLocalità], [CodiceAtleta], [NumPassaggio])
)
