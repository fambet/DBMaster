SELECT DISTINCTROW
  MeetingRiepilogoStatistico.IdLocalità,
  MeetingRiepilogoStatistico.DescLocalità,
  [Regioni]![Nazione] AS Regione,
  MeetingRiepilogoStatistico.CodiceSocietà,
  MeetingRiepilogoStatistico.Denominazione,
  Società.Città,
  Società.Responsabile AS Espr1,
  nz(
    [AtletiFemmineTot]![NumAtleti],
    0
  ) AS NrF,
  nz(
    [AtletiMaschiTot]![NumAtleti], 0
  ) AS NrM,
  Max(
    IIf(
      [AtletiFemmineTot]![NumAtleti] Is Not Null,
      [AtletiFemmineTot]![NumAtleti],
      0
    )
  ) + Max(
    IIf(
      [AtletiMaschiTot]![NumAtleti] Is Not Null,
      [AtletiMaschiTot]![NumAtleti],
      0
    )
  ) AS Tot,
  Sum(
    [MeetingRiepilogoStatistico]![PrGrM]
  ) AS PrGrM,
  Sum(
    [MeetingRiepilogoStatistico]![PrGrF]
  ) AS PrGrF,
  Sum(
    [MeetingRiepilogoStatistico]![PrGrM]
  ) + Sum(
    [MeetingRiepilogoStatistico]![PrGrF]
  ) AS TotPG,
  Sum(
    [MeetingRiepilogoStatistico]![StaffF]
  ) AS StaffF,
  Sum(
    [MeetingRiepilogoStatistico]![StaffM]
  ) AS StaffM,
  Sum(
    [MeetingRiepilogoStatistico]![StaffZ]
  ) AS StaffZ,
  Sum(
    [MeetingRiepilogoStatistico]![StaffF]
  ) + Sum(
    [MeetingRiepilogoStatistico]![StaffM]
  ) + Sum(
    [MeetingRiepilogoStatistico]![StaffM]
  ) AS Staff
FROM
  Società
  INNER JOIN (
    (
      MeetingRiepilogoStatistico
      LEFT JOIN AtletiFemmineTot ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiFemmineTot.CodSocietà
    )
    LEFT JOIN AtletiMaschiTot ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiMaschiTot.CodSocietà
  ) ON Società.CodSocietà = MeetingRiepilogoStatistico.CodiceSocietà
GROUP BY
  MeetingRiepilogoStatistico.IdLocalità,
  MeetingRiepilogoStatistico.DescLocalità,
  [Regioni]![Nazione],
  MeetingRiepilogoStatistico.CodiceSocietà,
  MeetingRiepilogoStatistico.Denominazione,
  Società.Città,
  Società.Responsabile,
  nz(
    [AtletiFemmineTot]![NumAtleti],
    0
  ),
  nz(
    [AtletiMaschiTot]![NumAtleti], 0
  )
ORDER BY
  MeetingRiepilogoStatistico.Denominazione;
