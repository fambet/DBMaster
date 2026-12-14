CREATE TABLE [Staffette_ClassificaSocieta_Appoggio] (
  [IdGaraLocalità] LONG,
  [CodSocietà] VARCHAR (10),
  [CategoriaStaffetta] VARCHAR (4),
  [Sesso] VARCHAR (1),
  [TempoStaffetta] DOUBLE,
  [Registrazione] LONG CONSTRAINT [Registrazione] UNIQUE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdGaraLocalità], [CodSocietà], [CategoriaStaffetta], [Sesso])
)
