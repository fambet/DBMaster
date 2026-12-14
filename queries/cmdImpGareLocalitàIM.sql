INSERT INTO GareLocalità (
  Turno, IdLocalità, GaraNum, IdGara,
  Sesso, Categoria, Stampato, IdVasca,
  PunteggioTab, FlagPunteggio, Arrotonda,
  IdGaraLocalitàOld, TipoCrono, Corsie,
  ClassificaPerAnno, Livello, giovanissimi,
  PrgPerAnno, TrasferimentoFin, intervalloGara,
  inizioGara, Cronologico, Pausa, DueAtletiCorsia
)
SELECT
  GareLocalitàImp.Turno,
  GareLocalitàImp.IdLocalità,
  GareLocalitàImp.GaraNum,
  GareLocalitàImp.IdGara,
  GareLocalitàImp.Sesso,
  GareLocalitàImp.Categoria,
  GareLocalitàImp.Stampato,
  GareLocalitàImp.IdVasca,
  GareLocalitàImp.PunteggioTab,
  GareLocalitàImp.FlagPunteggio,
  GareLocalitàImp.Arrotonda,
  GareLocalitàImp.IdGaraLocalità,
  GareLocalitàImp.TipoCrono,
  GareLocalitàImp.Corsie,
  GareLocalitàImp.ClassificaPerAnno,
  GareLocalitàImp.Livello,
  GareLocalitàImp.giovanissimi,
  GareLocalitàImp.PrgPerAnno,
  GareLocalitàImp.TrasferimentoFin,
  GareLocalitàImp.intervalloGara,
  GareLocalitàImp.inizioGara,
  GareLocalitàImp.Cronologico,
  GareLocalitàImp.Pausa,
  GareLocalitàImp.DueAtletiCorsia
FROM
  GareLocalitàImp
  LEFT JOIN GareLocalità ON (
    GareLocalitàImp.IdLocalità = GareLocalità.IdLocalità
  )
  AND (
    GareLocalitàImp.IdGara = GareLocalità.IdGara
  )
  AND (
    GareLocalitàImp.Sesso = GareLocalità.Sesso
  )
  AND (
    GareLocalitàImp.Turno = GareLocalità.Turno
  )
  AND (
    GareLocalitàImp.Categoria = GareLocalità.Categoria
  )
WHERE
  (
    (
      (GareLocalità.IdLocalità) Is Null
    )
    AND (
      (GareLocalità.IdGara) Is Null
    )
    AND (
      (GareLocalità.Sesso) Is Null
    )
    AND (
      (GareLocalità.Categoria) Is Null
    )
    AND (
      (GareLocalità.Turno) Is Null
    )
  );
