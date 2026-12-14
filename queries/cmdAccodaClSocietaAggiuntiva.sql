INSERT INTO ClSocietaAggiuntiva (
  TipoClassifica, CodSocietà, Punti,
  Oro, Argento, Bronzo, IdLocalità,
  TipoAtleti
)
SELECT
  ImportClSocietaXls.Tipo,
  Società.CodSocietà,
  ImportClSocietaXls.Punti,
  Nz([ImportClSocietaXls]![Ori], 0) AS Ori,
  Nz([ImportClSocietaXls]![Arg], 0) AS Arg,
  Nz([ImportClSocietaXls]![Bro], 0) AS Bro,
  [Forms]![LocalitàDati]![IdLocalità] AS IdLocalità,
  ImportClSocietaXls.Tipo
FROM
  ImportClSocietaXls
  INNER JOIN Società ON ImportClSocietaXls.Società = Società.Società;
