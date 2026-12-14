UPDATE
  (
    MeetingStaffette
    INNER JOIN GareLocalità ON MeetingStaffette.IdGaraLocalità = GareLocalità.IdGaraLocalità
  )
  INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
SET
  MeetingStaffette.Punteggio = [MeetingStaffette]![Punteggio] * [Località]![CoefficienteJolly]
WHERE
  (
    (
      (MeetingStaffette.Punteggio) > 0
    )
    AND (
      (
        MeetingStaffette.CategoriaStaffetta
      ) > "0"
    )
    AND (
      (MeetingStaffette.Valida) = Yes
    )
    AND (
      (GareLocalità.FlagPunteggio) = True
    )
    AND (
      (MeetingStaffette.PuntiJolly) = True
    )
    AND (
      (Località.CoefficienteJolly) > 1
    )
  );
