CREATE TABLE [LivelloGara] (
  [Livello] VARCHAR (1) CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [DescLivello] VARCHAR (50),
  [DescEng] VARCHAR (10),
  [Ordine] SHORT
)
