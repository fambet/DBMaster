CREATE TABLE [Ncomunicato] (
  [IdgaraLocalità] LONG CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [s_Generation] LONG,
  [NComunicato] SHORT,
  [s_Lineage] LONGBINARY,
  [NomeFile] VARCHAR (50),
  [s_GUID] GUID CONSTRAINT [s_GUID] UNIQUE,
  [Turno] SHORT
)
