SELECT
  QryRisultati.IdLocalità,
  QryRisultati.CodSocietà,
  QryRisultati.Punteggio
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.CodSocietà) <> DLookUp("CodiceFittizio", "DimCodici")
    )
    AND (
      (QryRisultati.EsitoGara) = 1
    )
    AND (
      (QryRisultati.Sesso) = "M"
    )
    AND (
      (QryRisultati.Turno) <= [turnoImp]
    )
  )
ORDER BY
  QryRisultati.Punteggio DESC;
