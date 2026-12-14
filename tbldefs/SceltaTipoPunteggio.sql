CREATE TABLE [SceltaTipoPunteggio] (
  [IdPunteggio] SHORT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [DescTipoPunteggio] VARCHAR (15),
  [DescColonnaReport] VARCHAR (7),
  [DescColonnaReportEN] VARCHAR (7)
)
