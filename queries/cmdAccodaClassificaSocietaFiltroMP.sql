INSERT INTO ClassificaSocietaTempFiltroMP (
  CodSocietà, IdGaraLocalità, Punteggio
)
SELECT
  QryRisultati.CodSocietà,
  QryRisultati.IdGaraLocalità,
  QryRisultati.Punteggio
FROM
  QryRisultati
  LEFT JOIN ClassificaSocietaTempFiltroMP ON (
    QryRisultati.CodSocietà = ClassificaSocietaTempFiltroMP.CodSocietà
  )
  AND (
    QryRisultati.IdGaraLocalità = ClassificaSocietaTempFiltroMP.IdGaraLocalità
  )
WHERE
  (
    (
      (QryRisultati.Punteggio) > 0
    )
    AND (
      (
        ClassificaSocietaTempFiltroMP.CodSocietà
      ) Is Null
    )
    AND (
      (
        ClassificaSocietaTempFiltroMP.IdGaraLocalità
      ) Is Null
    )
    AND (
      (QryRisultati.EsitoGara) = 1
    )
  )
ORDER BY
  QryRisultati.Punteggio DESC;
