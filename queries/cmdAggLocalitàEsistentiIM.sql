UPDATE
  Località
  INNER JOIN LocalitàImp ON (
    Località.Località = LocalitàImp.Località
  )
  AND (
    Località.DataManifestazione = LocalitàImp.DataManifestazione
  )
  AND (
    Località.TipoCampionato = LocalitàImp.TipoCampionato
  )
SET
  Località.IdLocalitàOld = LocalitàImp!IdLocalità,
  Località.Progressivogare = IIf(
    LocalitàImp!ProgressivoGare > Località!ProgressivoGare,
    LocalitàImp!ProgressivoGare, Località!ProgressivoGare
  ),
  Località.ProgressivoStaffette = IIf(
    LocalitàImp!ProgressivoStaffette > Località!ProgressivoStaffette,
    LocalitàImp!ProgressivoStaffette,
    Località!ProgressivoStaffette
  );
