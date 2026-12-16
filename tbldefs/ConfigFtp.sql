CREATE TABLE [ConfigFtp] (
  [Profilo] VARCHAR (20) CONSTRAINT [PK_ConfigFtp] PRIMARY KEY UNIQUE NOT NULL,
  [Server] VARCHAR (120),
  [Utente] VARCHAR (120),
  [PasswordCifrata] LONGTEXT,
  [CartellaRemota] VARCHAR (255)
)
