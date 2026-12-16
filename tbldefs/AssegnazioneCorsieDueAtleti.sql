CREATE TABLE [AssegnazioneCorsieDueAtleti] (
  [IDAssegnazioneCorsieDueAtleti] AUTOINCREMENT,
  [NumPartenti] SHORT,
  [NumCorsie] SHORT,
  [Ordine] SHORT,
  [Corsia] SHORT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([NumPartenti], [NumCorsie], [Ordine])
)
