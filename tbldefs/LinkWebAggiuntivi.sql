CREATE TABLE [LinkWebAggiuntivi] (
  [IdLocalità] LONG CONSTRAINT [LocalitàLinkWebAggiuntivi] REFERENCES [Località] ([Idlocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [LinkDesc] VARCHAR (150),
  [LinkPath] VARCHAR (150),
  [Percorso] VARCHAR (150)
)
