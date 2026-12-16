CREATE TABLE [GruppiCategoriaLocalità] (
  [IDGruppiCategoriaLocalità] AUTOINCREMENT,
  [IdLocalità] LONG CONSTRAINT [LocalitàGruppiCategoriaLocalità] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [GruppoCategoria] SHORT,
  [LimiteMin] SHORT,
  [LimiteMax] SHORT,
  [DescGruppo] VARCHAR (12),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [GruppoCategoria])
)
