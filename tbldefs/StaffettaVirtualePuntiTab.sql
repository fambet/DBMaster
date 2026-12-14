CREATE TABLE [StaffettaVirtualePuntiTab] (
  [TipoAtleta] VARCHAR (1),
  [PuntiTab] SINGLE,
  [CodSocietà] VARCHAR (10),
  [Sesso] VARCHAR (1),
  [Categoria] VARCHAR (4),
  [CodiceAtleta] VARCHAR (20) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [IdGara] VARCHAR (15),
  [IdGaraLocalità] LONG,
  [Tempo] VARCHAR (255),
  [DescRiga] VARCHAR (255)
)
