SELECT
  MeetingIscritti.IdLocalità,
  MeetingAtleti.CodSocietà,
  Max(
    nz(
      [AtletiFemmineTot]![NumAtleti],
      0
    ) + 0
  ) AS NumF,
  Max(
    nz(
      [AtletiMaschiTot]![NumAtleti], 0
    ) + 0
  ) AS NumM,
  [NumF] + [NumM] AS Tot,
  Max(
    nz([qryGareUominiTot]![NumGare], 0) + 0
  ) AS PrGrU,
  Max(
    Nz([qryGareDonneTot]![NumGare], 0) + 0
  ) AS PrGrF,
  [PrGrU] + [PrGrF] AS TotPG
FROM
  (
    (
      (
        (
          (
            MeetingAtleti
            INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
          )
          INNER JOIN MeetingIscrizioni ON (
            MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
          )
          AND (
            MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
          )
        )
        LEFT JOIN AtletiFemmineTot ON MeetingAtleti.CodSocietà = AtletiFemmineTot.CodSocietà
      )
      LEFT JOIN AtletiMaschiTot ON MeetingAtleti.CodSocietà = AtletiMaschiTot.CodSocietà
    )
    LEFT JOIN qryGareDonneTot ON MeetingAtleti.CodSocietà = qryGareDonneTot.CodSocietà
  )
  LEFT JOIN qryGareUominiTot ON MeetingAtleti.CodSocietà = qryGareUominiTot.CodSocietà
GROUP BY
  MeetingIscritti.IdLocalità,
  MeetingAtleti.CodSocietà;
