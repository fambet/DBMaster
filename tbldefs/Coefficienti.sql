CREATE TABLE [Coefficienti] (
  [IdgaraLocalità] LONG,
  [IdGara] VARCHAR (15),
  [Categoria] VARCHAR (50),
  [Sesso] VARCHAR (1),
  [Numero] LONG,
  [Coefficiente] SINGLE,
  [Coefficiente2] SINGLE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdgaraLocalità], [Categoria], [Sesso])
)
