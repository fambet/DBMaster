PARAMETERS [Forms]![ImpostaLocalitàMeeting]![CercaLocalità] Long;
TRANSFORM
  CInt(
    nz(
      Count([CodiceAtleta]),
      0
    )
  ) AS Espr1
SELECT
  QryRisultati3_Bis.Società,
  Count(QryRisultati3_Bis.CodiceAtleta) AS TotaleAtleti
FROM
  QryRisultati3_Bis
GROUP BY
  QryRisultati3_Bis.Società
PIVOT
  QryRisultati3_Bis.TipoAtleta In ("Agonisti", "Master");
