CREATE TABLE [PTPosizioni] (
  [IdManifestazione] LONG,
  [Turno] LONG,
  [IdGara] LONG,
  [PosizioneGara] LONG,
  [SerieCrono] LONG,
   CONSTRAINT [PK_PTPosizioni] PRIMARY KEY ([IdManifestazione], [Turno], [IdGara], [PosizioneGara])
)
