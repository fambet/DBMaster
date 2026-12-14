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
  Max(
    IIf(
      [AtletiFemmineTotAgonisti]![NumAtleti] Is Not Null,
      [AtletiFemmineTotAgonisti]![NumAtleti],
      0
    )
  ) AS NrFA,
  Max(
    IIf(
      [AtletiMaschiTotAgonisti]![NumAtleti] Is Not Null,
      [AtletiMaschiTotAgonisti]![NumAtleti],
      0
    )
  ) AS NrMA,
  Max(
    IIf(
      [AtletiFemmineTotAgonisti]![NumAtleti] Is Not Null,
      [AtletiFemmineTotAgonisti]![NumAtleti],
      0
    )
  ) + Max(
    IIf(
      [AtletiMaschiTotAgonisti]![NumAtleti] Is Not Null,
      [AtletiMaschiTotAgonisti]![NumAtleti],
      0
    )
  ) AS TotA,
  Max(
    IIf(
      [AtletiFemmineTotMaster]![NumAtleti] Is Not Null,
      [AtletiFemmineTotMaster]![NumAtleti],
      0
    )
  ) AS NrFM,
  Max(
    IIf(
      [AtletiMaschiTotMaster]![NumAtleti] Is Not Null,
      [AtletiMaschiTotMaster]![NumAtleti],
      0
    )
  ) AS NrMM,
  Max(
    IIf(
      [AtletiFemmineTotMaster]![NumAtleti] Is Not Null,
      [AtletiFemmineTotMaster]![NumAtleti],
      0
    )
  ) + Max(
    IIf(
      [AtletiMaschiTotMaster]![NumAtleti] Is Not Null,
      [AtletiMaschiTotMaster]![NumAtleti],
      0
    )
  ) AS TotM,
  Regioni.Codice
FROM
  (
    (
      (
        (
          Regioni
          INNER JOIN (
            Società
            INNER JOIN MeetingRiepilogoStatistico ON Società.CodSocietà = MeetingRiepilogoStatistico.CodiceSocietà
          ) ON Regioni.Codice = Società.Regione
        )
        LEFT JOIN AtletiFemmineTotMaster ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiFemmineTotMaster.CodSocietà
      )
      LEFT JOIN AtletiFemmineTotAgonisti ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiFemmineTotAgonisti.CodSocietà
    )
    LEFT JOIN AtletiMaschiTotMaster ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiMaschiTotMaster.CodSocietà
  )
  LEFT JOIN AtletiMaschiTotAgonisti ON MeetingRiepilogoStatistico.CodiceSocietà = AtletiMaschiTotAgonisti.CodSocietà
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
  Regioni.Codice
ORDER BY
  Regioni.Straniera,
  Regioni.Regione,
  MeetingRiepilogoStatistico.Denominazione;
