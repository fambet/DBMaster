CREATE TABLE [staffettaVirtualeNonValide] (
  [TipoAtleta] VARCHAR (1),
  [CodSocietà] VARCHAR (10),
  [Categoria] VARCHAR (4),
  [Sesso] VARCHAR (1),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodSocietà], [Categoria], [Sesso])
)
