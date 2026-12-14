INSERT INTO ClSocietaAggiuntiva (
  TipoClassifica, CodSocietà, Punti,
  Oro, Argento, Bronzo, IdLocalità
)
SELECT
  ImportClSocietaXls.Tipo,
  Società.CodSocietà,
  ImportClSocietaXls.Punti,
  ImportClSocietaXls.Ori,
  ImportClSocietaXls.Arg,
  ImportClSocietaXls.Bro,
  [Forms]![LocalitàDati]![IdLocalità] AS IdLocalità
FROM
  ImportClSocietaXls
  INNER JOIN Società ON ImportClSocietaXls.Società = Società.Società;
