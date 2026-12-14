CREATE TABLE [StaffettaVirtualePuntiTabTempM] (
  [PuntiTab] SINGLE,
  [TipoAtleta] VARCHAR (1),
  [CodSocietà] VARCHAR (10),
  [Sesso] VARCHAR (1),
  [Categoria] VARCHAR (4),
  [CodiceAtleta] VARCHAR (20),
  [IdGara] VARCHAR (15),
  [IdGaraLocalità] LONG,
  [Tempo] VARCHAR (255),
  [DescRiga] VARCHAR (255),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([TipoAtleta], [CodSocietà])
)
