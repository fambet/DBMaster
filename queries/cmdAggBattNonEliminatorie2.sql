UPDATE
  ParametriSerie
  INNER JOIN MeetingIscrizioni ON ParametriSerie.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Batteria = [ParametriSerie]![NumSerie] - [MeetingIscrizioni]![Serie] + 1
WHERE
  (
    (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
  );
