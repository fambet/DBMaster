CREATE TABLE [TempiRecordAtleti] (
  [IdLocalità] LONG CONSTRAINT [LocalitàTempiRecordAtleti] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [IdRecord] LONG,
  [Atleta] VARCHAR (120),
  [Societa] VARCHAR (50),
  [AnnoRif] SHORT,
  [Localita] VARCHAR (50),
  [DataRif] DATETIME,
  [Vasca] SHORT
)
