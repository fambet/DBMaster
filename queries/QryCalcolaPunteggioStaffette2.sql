UPDATE
  MeetingStaffette
  INNER JOIN GareLocalità ON MeetingStaffette.IdGaraLocalità = GareLocalità.IdGaraLocalità
SET
  MeetingStaffette.Punteggio = IIf(
    [MeetingStaffette]![TipoAtleta] = "A",
    [Forms]![LocalitàDati]![PunteggioMinimoStaffette2],
    [Forms]![LocalitàDati]![PunteggioMinimoStaffette]
  )
WHERE
  (
    (
      (MeetingStaffette.Piazzamento) >= DMax(
        "Graduatoria", "PunteggiStaffette",
        "IdLocalità = " & [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
      ) + 1
      And (MeetingStaffette.Piazzamento) < 99
    )
    AND (
      (MeetingStaffette.Valida) = Yes
    )
    AND (
      (GareLocalità.FlagPunteggio) = True
    )
  );
