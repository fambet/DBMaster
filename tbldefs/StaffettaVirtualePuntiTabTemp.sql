CREATE TABLE [StaffettaVirtualePuntiTabTemp] (
  [TipoAtleta] VARCHAR (1),
  [PuntiTab] SINGLE,
  [CodSocietà] VARCHAR (10),
  [Sesso] VARCHAR (1),
  [Categoria] VARCHAR (4),
  [CodiceAtleta] VARCHAR (20),
  [IdGara] VARCHAR (15),
  [IdGaraLocalità] LONG,
  [Tempo] VARCHAR (255),
  [DescRiga] VARCHAR (255),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodSocietà], [Sesso], [Categoria])
)
