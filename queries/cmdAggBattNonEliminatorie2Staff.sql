UPDATE
  ParametriSerie
  INNER JOIN qryMeetingIscrizioniAggBattStaff ON (
    ParametriSerie.IdgaraLocalità = qryMeetingIscrizioniAggBattStaff.IdGaraLocalità
  )
  AND (
    ParametriSerie.GruppoEta = qryMeetingIscrizioniAggBattStaff.GruppoEtà
  )
SET
  qryMeetingIscrizioniAggBattStaff.Batteria = [Parametriserie]![NumSerie] - [Serie] + 1;
