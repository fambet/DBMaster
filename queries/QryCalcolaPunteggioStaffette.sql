UPDATE
  (
    MeetingStaffette
    INNER JOIN PunteggiStaffette ON (
      MeetingStaffette.IdLocalità = PunteggiStaffette.IdLocalità
    )
    AND (
      MeetingStaffette.Piazzamento = PunteggiStaffette.Graduatoria
    )
  )
  INNER JOIN GareLocalità ON MeetingStaffette.IdGaraLocalità = GareLocalità.IdGaraLocalità
SET
  MeetingStaffette.Punteggio = IIf(
    [MeetingStaffette]![TipoAtleta] = "A",
    [PunteggiStaffette]![Punteggio2],
    [PunteggiStaffette]![Punteggio]
  )
WHERE
  (
    (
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
  );
