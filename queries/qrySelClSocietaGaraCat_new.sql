INSERT INTO ClassificaSocietaTemp (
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
  QryRisultati
  INNER JOIN Società ON QryRisultati.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (QryRisultati.Punteggio) > 0
    )
    AND (
      (QryRisultati.Piazzamento) <= [limitePiazzamento]
    )
    AND (
      (QryRisultati.Turno) <= [turnoImp]
    )
    AND (
      (QryRisultati.EsitoGara) = 1
    )
  )
ORDER BY
  QryRisultati.Punteggio DESC;
