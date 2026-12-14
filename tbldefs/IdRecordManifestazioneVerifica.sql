CREATE TABLE [IdRecordManifestazioneVerifica] (
  [IdRecord] AUTOINCREMENT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Registrazione] LONG,
  [TempoGara] SINGLE,
  [Piazzamento] SHORT
)
