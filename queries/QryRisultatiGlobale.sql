SELECT TOP 1
  QryRisultati.IdGaraLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum
FROM
  (
    Distanze
    INNER JOIN QryRisultati ON Distanze.IdGara = QryRisultati.IdGara
  )
  INNER JOIN GareLocalità ON QryRisultati.IdGaraLocalità = GareLocalità.IdGaraLocalità
WHERE
  (
    (
      (QryRisultati.EsitoGara) <> 4
    )
    AND (
      (QryRisultati.Piazzamento) <> 0
      And (QryRisultati.Piazzamento) <> 99
    )
  )
ORDER BY
  GareLocalità.Turno DESC,
  GareLocalità.GaraNum DESC;
UNION
SELECT
  qryUltimaStaffetta.IdGaraLocalità,
  qryUltimaStaffetta.Turno,
  qryUltimaStaffetta.GaraNum
FROM
  qryUltimaStaffetta;
