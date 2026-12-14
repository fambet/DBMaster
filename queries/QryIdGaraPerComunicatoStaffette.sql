SELECT
  Min(
    [MeetingStaffette]![IdGaraLocalità]
  ) AS IdGaraLocalità
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.Turno) = [Forms]![ImpostaLocalitàMeeting]![Turno]
    )
  );
