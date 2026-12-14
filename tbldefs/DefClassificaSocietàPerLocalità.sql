CREATE TABLE [DefClassificaSocietàPerLocalità] (
  [IdLocalità] LONG,
  [Categoria] VARCHAR (4),
  [ClassificaSocietàPerCat] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [Categoria], [ClassificaSocietàPerCat])
)
