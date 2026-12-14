UPDATE
  ParametriSerie
  INNER JOIN qryMeetingIscrizioniAggBattStaff ON (
    ParametriSerie.IdgaraLocalità = qryMeetingIscrizioniAggBattStaff.IdGaraLocalità
  )
  AND (
    ParametriSerie.GruppoEta = qryMeetingIscrizioniAggBattStaff.GruppoEtà
  )
SET
  qryMeetingIscrizioniAggBattStaff.Serie = IIf(
    [OrdineTempoIscrizione] < [Limite],
    - Int(
      - [OrdineTempoIscrizione] / [ParametriSerie]![NumPartenti]
    ),
    [Parametriserie]![NumSerie]
  );
