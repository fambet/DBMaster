SELECT
  QryRisultatiPerProgrammaSocieta.*,
  MeetingRiepilogoStatisticoTot2.Tot,
  MeetingRiepilogoStatisticoTot2.TotPG
FROM
  MeetingRiepilogoStatisticoTot2
  INNER JOIN QryRisultatiPerProgrammaSocieta ON (
    MeetingRiepilogoStatisticoTot2.IdLocalità = QryRisultatiPerProgrammaSocieta.IdLocalità
  )
  AND (
    MeetingRiepilogoStatisticoTot2.CodSocietà = QryRisultatiPerProgrammaSocieta.CodSocietà
  );
