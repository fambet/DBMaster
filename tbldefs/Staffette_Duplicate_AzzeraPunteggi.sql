CREATE TABLE [Staffette_Duplicate_AzzeraPunteggi] (
  [IdGaraLocalità] LONG,
  [CodSocietà] VARCHAR (10),
  [CategoriaStaffetta] VARCHAR (4),
  [Sesso] VARCHAR (1),
  [TempoStaffetta] DOUBLE,
  [Registrazione] LONG CONSTRAINT [Registrazione] UNIQUE
)
