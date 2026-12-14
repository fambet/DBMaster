SELECT
  QryRisultati.GaraNum,
  QryRisultati.DescGara,
  QryRisultati.Categoria,
  QryRisultati.DescCategoria,
  QryRisultati.Sesso,
  QryRisultati.DescSesso,
  QryRisultati.AnnoNascita,
  Count(QryRisultati.IdAtleta) AS Iscritti,
  IIf(
    [TempoI] > 0,
    Int(
      (
        Min([TempoI])
      ) / 60
    ),
    ""
  ) AS MinI,
  IIf(
    [TempoI] > 0,
    Int(
      Min([TempoI]) -(
        Int(
          (
            Min([TempoI])
          ) / 60
        )
      ) * 60
    ),
    ""
  ) AS SecI,
  IIf(
    [TempoI] > 0,
    Min([TempoI]) - Int(
      Min([TempoI])
    ),
    ""
  ) AS CentI
FROM
  QryRisultati
GROUP BY
  QryRisultati.GaraNum,
  QryRisultati.DescGara,
  QryRisultati.Categoria,
  QryRisultati.DescCategoria,
  QryRisultati.Sesso,
  QryRisultati.DescSesso,
  QryRisultati.AnnoNascita;
