CREATE TABLE [TempiRecordEsp] (
  [IdLocalità] LONG,
  [IdRecord] LONG,
  [Cat] VARCHAR (4),
  [Gara] VARCHAR (255),
  [Sesso] VARCHAR (255),
  [Atleta] VARCHAR (255),
  [Societa] VARCHAR (50),
  [TempoRecord] SINGLE,
  [AnnoRif] SHORT,
  [Vasca] SHORT,
  [Localita] VARCHAR (50),
  [DataRif] DATETIME,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdRecord], [Atleta])
)
