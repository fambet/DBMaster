SELECT DISTINCTROW
  MeetingRiepilogoStatistico.IdLocalità,
  MeetingRiepilogoStatistico.DescLocalità,
  Regioni.Straniera,
  IIf(
    [Regioni]![Straniera], [Regioni]![Nazione],
    [Regioni]![Regione]
  ) AS Regione,
  Regioni.Regione AS DescRegione,
  Regioni.Nazione,
  Regioni.DescNazione,
  MeetingRiepilogoStatistico.CodiceSocietà,
  MeetingRiepilogoStatistico.Denominazione,
  Società.Città,
  Max(
    IIf(
      [AtletiFemmineTot]![NumAtleti] Is Not Null,
      [AtletiFemmineTot]![NumAtleti],
      0
    )
  ) AS NrF,
  Max(
    IIf(
      [AtletiMaschiTot]![NumAtleti] Is Not Null,
      [AtletiMaschiTot]![NumAtleti],
      0
    )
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
    [MeetingRiepilogoStatistico]![StaffZ]
  ) AS Staff,
  Regioni.Codice
FROM
  Regioni
  INNER JOIN (
    Società
    INNER JOIN (
      (
        MeetingRiepilogoStatistico
        LEFT JOIN AtletiFemmineTot ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiFemmineTot.CodSocietà
      )
      LEFT JOIN AtletiMaschiTot ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiMaschiTot.CodSocietà
    ) ON Società.CodSocietà = MeetingRiepilogoStatistico.CodiceSocietà
  ) ON Regioni.Codice = Società.CodRegSocietà
GROUP BY
  MeetingRiepilogoStatistico.IdLocalità,
  MeetingRiepilogoStatistico.DescLocalità,
  Regioni.Straniera,
  IIf(
    [Regioni]![Straniera], [Regioni]![Nazione],
    [Regioni]![Regione]
  ),
  Regioni.Regione,
  Regioni.Nazione,
  Regioni.DescNazione,
  MeetingRiepilogoStatistico.CodiceSocietà,
  MeetingRiepilogoStatistico.Denominazione,
  Società.Città,
  Regioni.Codice
ORDER BY
  Regioni.Straniera,
  Regioni.Regione,
  MeetingRiepilogoStatistico.Denominazione;
