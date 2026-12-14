CREATE TABLE [SceltaColonnaCodice] (
  [IdTipo] SHORT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [DescTipo] VARCHAR (15),
  [DescColonnaReport] VARCHAR (7),
  [DescColonnaReportEn] VARCHAR (7)
)
