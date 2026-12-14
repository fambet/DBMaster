CREATE TABLE [GruppiCategoriaDef] (
  [GruppoCategoria] SHORT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [LimiteMin] SHORT,
  [LimiteMax] LONG,
  [DescGruppo] VARCHAR (12)
)
