CREATE TABLE [MedaglieClassificaSocieta] (
  [IdLocalità] LONG,
  [CodSocietà] VARCHAR (255),
  [Oro] DOUBLE,
  [Argento] DOUBLE,
  [Bronzo] DOUBLE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [CodSocietà])
)
