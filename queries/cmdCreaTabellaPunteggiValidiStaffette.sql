SELECT
  Staffette.IdGaraLocalità,
  Staffette.Sesso,
  Staffette.CategoriaStaffetta AS Categoria,
  Count(Staffette.CodSocietà) AS NumPartecipanti,
  - Int(
    - [NumPartecipanti] * Max(
      [Località]![PercentualePunteggiStaff]
    ) / 100
  ) AS LimitePosizione INTO LimiteClassificaPunteggiValidi
FROM
  (
    Località
    INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
  )
  INNER JOIN (
    StampaRisultati
    INNER JOIN Staffette ON StampaRisultati.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (Staffette.EsitoGara) <> 2
    )
    AND (
      (Staffette.Valida) = True
    )
    AND (
      (GareLocalità.FlagPunteggio) = True
    )
  )
GROUP BY
  Staffette.IdGaraLocalità,
  Staffette.Sesso,
  Staffette.CategoriaStaffetta;
