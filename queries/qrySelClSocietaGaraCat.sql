INSERT INTO ClassificaSocietaTempFiltroGaraCat (
  IdLocalità, CodSocietà, CodiceAtleta,
  IdGara, Categoria, IdGaraLocalità,
  Punteggio, IdFascia, Piazzamento,
  Turno
)
SELECT
  QryRisultati.IdLocalità,
  QryRisultati.CodSocietà,
  QryRisultati.CodiceAtleta,
  QryRisultati.IdGara,
  QryRisultati.Categoria,
  QryRisultati.IdGaraLocalità,
  QryRisultati.Punteggio,
  Società.IdFascia,
  QryRisultati.Piazzamento,
  QryRisultati.Turno
FROM
  (
    QryRisultati
    LEFT JOIN ClassificaSocietaTemp ON (
      QryRisultati.CodiceAtleta = ClassificaSocietaTemp.CodiceAtleta
    )
    AND (
      QryRisultati.IdGara = ClassificaSocietaTemp.IdGara
    )
  )
  INNER JOIN Società ON QryRisultati.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (QryRisultati.Punteggio) > 0
    )
    AND (
      (QryRisultati.Turno) <= [turnoImp]
    )
    AND (
      (QryRisultati.EsitoGara) = 1
    )
    AND (
      (QryRisultati.Sesso) = IIf(
        [SessoImp] = "Z", [QryRisultati]![Sesso],
        [SessoImp]
      )
    )
    AND (
      (ClassificaSocietaTemp.IdGara) Is Null
    )
    AND (
      (
        ClassificaSocietaTemp.CodiceAtleta
      ) Is Null
    )
  )
ORDER BY
  QryRisultati.Punteggio DESC;
