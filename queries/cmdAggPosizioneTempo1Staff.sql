UPDATE
  qryMeetingIscrizioniAggBattStaff
  INNER JOIN StampaProgramma ON qryMeetingIscrizioniAggBattStaff.IdGaraLocalità = StampaProgramma.IdGaraLocalità
SET
  qryMeetingIscrizioniAggBattStaff.OrdineTempoIscrizione = [posizioneTempoIscrizione];
