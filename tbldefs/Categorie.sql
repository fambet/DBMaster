CREATE TABLE [Categorie] (
  [AnnoRif] SHORT,
  [TipoAtleta] VARCHAR (1),
  [Sesso] VARCHAR (1),
  [AnnoNascita] SHORT,
  [Categoria] VARCHAR (4) CONSTRAINT [DescCategorieCategorie] REFERENCES [DescCategorie] ([Categoria]) ON UPDATE CASCADE ,
  [Età] SHORT,
  [ClassificaPerAnno] SHORT,
  [DescClassificaPerAnno] VARCHAR (50),
  [EtaStaffetta] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([TipoAtleta], [Sesso], [AnnoNascita])
)
