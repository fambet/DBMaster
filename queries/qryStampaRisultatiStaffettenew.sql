SELECT
  qryStampaRisultatiStaffettePP.*,
  Format(
    [TempiRecordMondialiStaffette]![Min],
    "00\."
  )& Format(
    [TempiRecordMondialiStaffette]![Sec],
    "00\."
  )& Format(
    [TempiRecordMondialiStaffette]![Cent],
    "00"
  ) AS RecordMo,
  Format(
    [TempiRecordEuropeiStaffette]![Min],
    "00\."
  )& Format(
    [TempiRecordEuropeiStaffette]![Sec],
    "00\."
  )& Format(
    [TempiRecordEuropeiStaffette]![Cent],
    "00"
  ) AS RecordEu,
  Format(
    [TempiRecordItalianiStaffette]![Min],
    "00\."
  )& Format(
    [TempiRecordItalianiStaffette]![Sec],
    "00\."
  )& Format(
    [TempiRecordItalianiStaffette]![Cent],
    "00"
  ) AS RecordIt,
  Format(
    [TempoBaseStaffette]![Min], "00\."
  )& Format(
    [TempoBaseStaffette]![Sec], "00\."
  )& Format(
    [TempoBaseStaffette]![Cent], "00"
  ) AS TempoBase
FROM
  (
    (
      (
        qryStampaRisultatiStaffettePP
        LEFT JOIN TempiRecordEuropeiStaffette ON (
          qryStampaRisultatiStaffettePP.CategoriaStaffetta = TempiRecordEuropeiStaffette.IdCategoria
        )
        AND (
          qryStampaRisultatiStaffettePP.Sesso = TempiRecordEuropeiStaffette.Sesso
        )
        AND (
          qryStampaRisultatiStaffettePP.IdGara = TempiRecordEuropeiStaffette.Gara
        )
        AND (
          qryStampaRisultatiStaffettePP.IdVasca = TempiRecordEuropeiStaffette.IdVasca
        )
      )
      LEFT JOIN TempiRecordMondialiStaffette ON (
        qryStampaRisultatiStaffettePP.IdGara = TempiRecordMondialiStaffette.Gara
      )
      AND (
        qryStampaRisultatiStaffettePP.CategoriaStaffetta = TempiRecordMondialiStaffette.IdCategoria
      )
      AND (
        qryStampaRisultatiStaffettePP.Sesso = TempiRecordMondialiStaffette.Sesso
      )
      AND (
        qryStampaRisultatiStaffettePP.IdVasca = TempiRecordMondialiStaffette.IdVasca
      )
    )
    LEFT JOIN TempiRecordItalianiStaffette ON (
      qryStampaRisultatiStaffettePP.IdGara = TempiRecordItalianiStaffette.Gara
    )
    AND (
      qryStampaRisultatiStaffettePP.CategoriaStaffetta = TempiRecordItalianiStaffette.IdCategoria
    )
    AND (
      qryStampaRisultatiStaffettePP.Sesso = TempiRecordItalianiStaffette.Sesso
    )
    AND (
      qryStampaRisultatiStaffettePP.IdVasca = TempiRecordItalianiStaffette.IdVasca
    )
  )
  LEFT JOIN TempoBaseStaffette ON (
    qryStampaRisultatiStaffettePP.IdGara = TempoBaseStaffette.Gara
  )
  AND (
    qryStampaRisultatiStaffettePP.IdVasca = TempoBaseStaffette.IdVasca
  )
  AND (
    qryStampaRisultatiStaffettePP.CategoriaStaffetta = TempoBaseStaffette.IdCategoria
  )
  AND (
    qryStampaRisultatiStaffettePP.Sesso = TempoBaseStaffette.Sesso
  );
