UPDATE
  (
    GareLocalità
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
SET
  MeetingIscrizioni.Punteggio = [MeetingIscrizioni]![Punteggio] * [Località]![CoefficienteJolly]
WHERE
  (
    (
      (MeetingIscrizioni.Punteggio) > 0
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (MeetingIscrizioni.GaraValida) = True
    )
    AND (
      (MeetingIscrizioni.FlagPunti) = True
    )
    AND (
      (GareLocalità.FlagPunteggio) = True
    )
    AND (
      (MeetingIscrizioni.PuntiJolly) = True
    )
    AND (
      (Località.CoefficienteJolly) > 1
    )
  );
