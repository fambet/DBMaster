UPDATE
  MeetingStaffette
  INNER JOIN MeetingAtleti ON MeetingStaffette.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
SET
  MeetingStaffette.Sesso = [MeetingAtleti]![Sesso]
WHERE
  (
    (
      (MeetingStaffette.CodiceAtleta1) = [Forms]![MeetingAtleti]![CodiceAtleta]
    )
    AND (
      (MeetingStaffette.Sesso) <> "z"
    )
  );
