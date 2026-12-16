CREATE TABLE [DescCategorie] (
  [Ordinamento] SHORT,
  [Categoria] VARCHAR (4) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [DescCategoria] VARCHAR (15),
  [DescCategoria2] VARCHAR (20),
  [TipoAtleta] VARCHAR (1)
)
