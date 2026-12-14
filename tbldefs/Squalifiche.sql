CREATE TABLE [Squalifiche] (
  [CodiceSqualifica] SHORT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Sigla] VARCHAR (1),
  [Squalifica] VARCHAR (50)
)
